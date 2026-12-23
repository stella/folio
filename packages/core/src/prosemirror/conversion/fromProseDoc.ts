import { panic, TaggedError, type TaggedErrorClass } from "better-result";
import type { Mark, Node as PMNode } from "prosemirror-model";
import { Fragment } from "prosemirror-model";
/**
 * ProseMirror to Document Conversion
 *
 * Converts a ProseMirror document back to our Document type.
 * This enables round-trip editing: DOCX -> Document -> PM -> Document -> DOCX
 *
 * Key responsibilities:
 * - Coalesce consecutive text with same marks into single Runs
 * - Preserve paragraph attributes (paraId, textId, formatting)
 * - Handle marks -> TextFormatting conversion
 */

import {
  DRAWING_RAW_XML_MODES,
  finalizeParagraphFormatting,
  gridSpanInColumns,
  relationshipIdOf,
  setDocumentBodyComments,
} from "@stll/docx-core/model";
import {
  readerCapturesOf,
  registerStatedParagraphFormatting,
  survivingComments,
} from "@stll/docx-core/ops";

import { removeCommentMarkers } from "../../docx/commentAnchorIndex";
import { expectNoteMarkerAttrs } from "../../internal/noteMarkerAttrs";
import { getFindParagraphText } from "../../utils/findReplace";
import { canonicalHexId } from "../../utils/hexId";
import {
  assertNoteReferenceOccurrences,
  coalesceNoteReferenceOccurrences,
} from "../noteReferenceOccurrences";
import {
  effectiveParagraphNumbering,
  paragraphNumberingSourcesFromBoundary,
} from "../numberingAttr";
import { rowGridOmissions } from "../rowGridOmissions";
import {
  marksToTextFormatting,
  type MarksToTextFormattingOptions,
  sameFormattingValue,
} from "../runFormattingFromMarks";

export { marksToTextFormatting } from "../runFormattingFromMarks";

import type { PresetLineDashVal } from "@stll/docx-core/model";

import { joinBookmarkRangesAcrossParagraphs } from "../../docx/bookmarkRangeJoin";
import { joinCommentRangesAcrossParagraphs } from "../../docx/commentRangeJoin";
import { completeCommentReferences } from "../../docx/commentReferenceCompletion";
import { buildSections } from "../../docx/documentParser";
import { copyLiftedTextBoxes } from "../../docx/drawingGroupChildren";
import { normalizeFoldedListNumbers } from "../../docx/foldedListNumberFields";
import { getDocumentSourceStyles } from "../../docx/headerFooterVerbatim";
import {
  EDITED_PREVIEW_FINGERPRINT,
  imageRawXmlFingerprint,
} from "../../docx/imageRawXml";
import {
  isHyperlinkContent,
  isInlineSdtContent,
  isSimpleFieldReadContent,
} from "../../docx/inlineWrapperContent";
import { linkMergePropertyChanges } from "../../docx/mergePropertyChangeLinks";
import {
  paragraphNumberingReferenceId,
  sameStatedParagraphNumbering,
} from "../../docx/numberingReference";
import {
  assignParagraphIndentationProjection,
  copyDocumentParagraphPropertySourceContract,
  copyDocumentParagraphPropertySources,
  copyParagraphPropertyCapture,
  copyParagraphPropertySource,
  decodeTableCellParagraphSourcePayload,
  getDocumentParagraphPropertySourceContract,
  getParagraphPropertySource,
  getParagraphPropertySourceCandidate,
  getParagraphPropertySourceToken,
  getParagraphPropertySourceTransferId,
  getProseDocumentParagraphPropertySourceContract,
  getProseParagraphPropertySourceToken,
  inspectParagraphSourceIdentity,
  isParagraphPropertySourceToken,
  linkParagraphPropertySourceCandidate,
  paragraphFormattingWithAuthoredIndentation,
  paragraphPropertySourceTokenMatchesContract,
  type ParagraphPropertySourceValidationCode,
  ParagraphPropertySourceValidationError,
  PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR,
  recreateProseNodeWithParagraphPropertySource,
  restoreTableCellsWithParagraphPropertySources,
  type TableCellParagraphPropertySourceBinding,
  visitDocumentStoryParagraphs,
  visitTableCellParagraphPropertySourceBindings,
} from "../../docx/paragraphPropertySource";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitDocxParagraphs,
} from "../../docx/paragraphTraversal";
import { refingerprintShapeAlternateContent } from "../../docx/shapeAlternateContent";
import { DATE_UTC_ATTRIBUTE } from "../../docx/trackedChangeInfo";
import { copiedWrapPolygon } from "../../docx/wrapPolygon";
import {
  isStyleSourcedParagraphNumbering,
  modelParagraphFormattingEmission,
} from "../../internal/paragraphFormattingSerialization";
import { recordDocumentBuilt } from "../../layout-engine/layoutInstrumentation";
import { createStyleEngine, type StyleEngine } from "../../style-engine";
import type {
  EffectExtentSlots,
  ImagePosition,
  ImageWrap,
  ImageWrapPolygon,
  PositionedBookmarkMarker,
  PreservedAttribute,
  SectionProperties,
  ShapeFill,
  ShapeOutline,
  WrapDistanceSlots,
} from "../../types/content";
import type {
  BlockContent,
  BlockCustomXml,
  BlockSdt,
  BookmarkEnd,
  BookmarkStart,
  BreakContent,
  CellMargins,
  ComplexField,
  Document,
  DocumentBody,
  DrawingAnchor,
  DrawingContent,
  Hyperlink,
  Image,
  InlineSdt,
  InlineWrapper,
  MathEquation,
  NoteReferenceContent,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  ParagraphMarkChange,
  ParagraphPropertyChange,
  PreservedInline,
  PreservedMarkup,
  Run,
  RunContent,
  SdtProperties,
  Shape,
  ShapeContent,
  SimpleField,
  StyleDefinitions,
  SymbolContent,
  TabContent,
  Table,
  TableBorders,
  TableCell,
  TableCellBlock,
  TableCellFormatting,
  TableFormatting,
  TableRow,
  TableRowFormatting,
  TextFormatting,
  TrackedChangeInfo,
} from "../../types/document";
import {
  normalizeShapeTextAnchor,
  presetDashForOutlineAttr,
} from "../../types/documentEnumValues";
import { type DeepReadonly, writableCopy } from "../../types/documentModel";
import { presetDashForCssBorderStyle } from "../../utils/borderCss";
import { canonicalJson } from "../../utils/canonicalJson";
import { mergeTextFormatting } from "../../utils/textFormattingMerge";
import { emuToPixels, emuToStrokePixels, pixelsToEmu } from "../../utils/units";
import {
  editedAlternateContent,
  unchangedAlternateContentXml,
} from "../alternateContentAttrs";
import {
  expectBlockCustomXmlAttrs,
  expectBlockSdtAttrs,
  expectCharacterStyleMarkAttrs,
  expectCommentMarkAttrs,
  expectFieldAttrs,
  expectFootnoteRefMarkAttrs,
  expectHardBreakAttrs,
  expectHyperlinkMarkAttrs,
  expectImageAttrs,
  expectInlineWrapperMarkAttrs,
  expectMathAttrs,
  expectPageBreakRunAttrs,
  expectParagraphAttrs,
  expectPreservedBlockAttrs,
  expectPreservedXmlAttrs,
  expectRunIdentityMarkAttrs,
  expectRunPropertyChangeMarkAttrs,
  expectSdtAttrs,
  expectShapeAttrs,
  expectSymbolAttrs,
  expectTabAttrs,
  expectTableAttrs,
  expectTableCellAttrs,
  expectTableRowAttrs,
  expectTextBoxAttrs,
  expectTrackedChangeMarkAttrs,
} from "../attrs";
import { readAuthoredTransform } from "../authoredTransformAttrs";
import {
  autospacingMatchesBase,
  hasAutospacingBaseSide,
} from "../autospacingBase";
import {
  bookmarkMarkerFromAttrs,
  expectBookmarkBoundaryAttrs,
} from "../bookmarkBoundaryAttrs";
import {
  paragraphRejectAttrPatch,
  paragraphRejectOriginalFormatting,
  removeParagraphPropertyChanges,
} from "../commands/propertyChangeScope";
import { trackedCommentBoundaryOwner } from "../commentBoundaryOwnership";
import { expectCommentRangeBoundaryAttrs } from "../commentRangeBoundaryAttrs";
import { expectCommentReferenceAttrs } from "../commentReferenceAttrs";
import { enclosingRevisionIds } from "../contentControlRevisions";
import { INLINE_WRAPPER_MARK_NAME } from "../extensions/marks/InlineWrapperExtension";
// `fromProseDoc` and `toProseDoc` are the two halves of one round-trip and
// already reference each other (`toProseDoc` imports `marksToTextFormatting`
// from here). Reusing the inverse converter to revert a stripped suggested
// run-property change closes that pair; both edges are call-time function
// references, so there is no initialization-order hazard.
// oxlint-disable-next-line import/no-cycle
import { textFormattingToMarks } from "../extensions/marks/markUtils";
import { COMMENT_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/CommentRangeBoundaryExtension";
import { MOVE_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/MoveRangeBoundaryExtension";
import { RANGE_ANCHOR_NODE_NAME } from "../extensions/nodes/RangeAnchorExtension";
import { fieldCommentCoverage } from "../fieldRepresentation";
import {
  inlineWrapperMember,
  inlineWrapperStackKey,
} from "../inlineWrapperStack";
import { completeNumberingForDoc } from "../listInstanceReferences";
import {
  hasListRendering,
  LIST_RENDERING_ATTR_KEYS,
  listRenderingFromAttrs as listRenderingFieldsFromAttrs,
} from "../listRenderingAttrs";
import { expectMoveRangeBoundaryAttrs } from "../moveRangeBoundaryAttrs";
import { resolveNumberedRefFields } from "../numberedRefFields";
import { directParagraphAlignment } from "../paragraphAlignment";
import { directionToAuthoredBidi } from "../paragraphDirection";
import type { StyleResolvedParagraphField } from "../paragraphFormattingProvenance";
import { paragraphIndentationFromFormatting } from "../paragraphIndentation";
import { directParagraphSpacing } from "../paragraphSpacing";
import { expectRangeAnchorAttrs } from "../rangeAnchorAttrs";
import { RUN_FORMATTING_MARK_NAMES } from "../runFormattingMarkNames";
import {
  canonicalPreservedAttribute,
  RUN_IDENTITY_MARK_NAME,
} from "../runIdentity";
import {
  paragraphFormattingForRun,
  paragraphRunStyleContext,
  resolveEffectiveRunStyleFormatting,
  resolveParagraphInheritedRunFormatting,
  type RunStyleResolver,
} from "../runStyleFormatting";
import type {
  InlineWrapperLayer,
  TrackedChangeMarkAttrs,
  TrackedRevisionAncestor,
} from "../schema/marks";
import { PRESERVED_XML_LEVELS } from "../schema/nodes";
import type {
  AlternateContentAttrs,
  AuthoredEmuAttrs,
  HardBreakAttrs,
  ImageAttrs,
  ImagePositionAttrs,
  ParagraphAttrs,
  ParagraphPropertyChangeAttrs,
  TableAttrs,
  TableCellAttrs,
  TableRowAttrs,
  TextBoxAttrs,
} from "../schema/nodes";
import { parseShapeGeometryAdjustments } from "../shapeGeometryAdjustments";
import {
  type TableRowCell,
  tableRowCells,
  type VerticalMerge,
} from "../tableRowCells";
import { expectTextBoxAnchorAttrs } from "../textBoxAnchorAttrs";
import { textBoxHostParagraph } from "../textBoxHostParagraph";
import {
  enclosingInsertionAncestors,
  inlineWrapperStackOf,
  trackedRevisionLayerOf,
} from "../trackedRevisionPath";
import { assertValidProseMirrorDocument } from "../validation";
import {
  HYPHEN_ELEMENT_MARK_NAME,
  hyphenElementRunContent,
} from "./hyphenTextCarriers";
import { hasSinkChildren } from "./preservedSinkCarriers";
import {
  decodeSdtListItems,
  sdtPropertiesFromAttrs,
  sdtPropertiesMatchAttrs,
} from "./sdtAttrs";

/**
 * The dash an `outlineStyle` attribute names.
 *
 * `"none"` is the explicit no-outline sentinel rather than a dash, so it
 * returns undefined here: the serializer's no-outline guard drops the `<a:ln>`
 * before this is called.
 */
function normalizeShapeOutlineDash(
  style: string | undefined,
): PresetLineDashVal | undefined {
  const dash = presetDashForOutlineAttr(style);
  return dash === undefined || dash === "none" ? undefined : dash;
}

function imagePositionFromAttrs(
  attrs: ImagePositionAttrs | undefined,
): ImagePosition | undefined {
  const horizontalPosition = attrs?.horizontal;
  const verticalPosition = attrs?.vertical;
  if (!horizontalPosition || !verticalPosition) {
    return undefined;
  }

  const horizontal: ImagePosition["horizontal"] = {
    relativeTo: horizontalPosition.relativeTo || "column",
  };
  if (horizontalPosition.align) {
    horizontal.alignment = horizontalPosition.align;
  }
  if (horizontalPosition.posOffset !== undefined) {
    horizontal.posOffset = horizontalPosition.posOffset;
  }

  const vertical: ImagePosition["vertical"] = {
    relativeTo: verticalPosition.relativeTo || "paragraph",
  };
  if (verticalPosition.align) {
    vertical.alignment = verticalPosition.align;
  }
  if (verticalPosition.posOffset !== undefined) {
    vertical.posOffset = verticalPosition.posOffset;
  }

  return { horizontal, vertical };
}

/**
 * The EMUs behind one pixel attribute of a drawing.
 *
 * `toProseDoc` carries the authored EMU beside every pixel value it derived,
 * because EMU → px → EMU does not land back on the same number. While the
 * pixel attribute still projects from the authored EMU nothing has moved it,
 * so the document gets its own value back; once an editor command has, the
 * pixel attribute is the truth and converts.
 */
const emuFromPixels = <Key extends string>(
  px: number,
  key: Key,
  authored: AuthoredEmuAttrs<Key> | undefined,
  project: (emu: number) => number,
): number => {
  const emu = authored?.[key];
  return emu !== undefined && project(emu) === px ? emu : pixelsToEmu(px);
};

/** The attributes every drawing's wrap insets and polygon live in. */
type WrapDistanceSource = {
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
  wrapDistanceSlots?: WrapDistanceSlots;
  wrapEffectExtentSlots?: EffectExtentSlots;
  wrapPolygon?: ImageWrapPolygon;
  _docxAuthoredEmu?: AuthoredEmuAttrs<
    "distTop" | "distBottom" | "distLeft" | "distRight"
  >;
};

/**
 * Copy the wrap insets, the slot each was authored on, and the wrap polygon
 * onto a wrap. Shared by the image, shape and text-box paths so one rule
 * decides when an inset keeps its authored EMU.
 */
const assignWrapDistances = (
  wrap: ImageWrap,
  attrs: WrapDistanceSource,
): void => {
  const authored = attrs._docxAuthoredEmu;
  if (attrs.distTop !== undefined) {
    wrap.distT = emuFromPixels(attrs.distTop, "distTop", authored, emuToPixels);
  }
  if (attrs.distBottom !== undefined) {
    wrap.distB = emuFromPixels(
      attrs.distBottom,
      "distBottom",
      authored,
      emuToPixels,
    );
  }
  if (attrs.distLeft !== undefined) {
    wrap.distL = emuFromPixels(
      attrs.distLeft,
      "distLeft",
      authored,
      emuToPixels,
    );
  }
  if (attrs.distRight !== undefined) {
    wrap.distR = emuFromPixels(
      attrs.distRight,
      "distRight",
      authored,
      emuToPixels,
    );
  }
  const slots = copiedWrapDistanceSlots(attrs.wrapDistanceSlots);
  if (slots !== undefined) {
    wrap.distanceSlots = slots;
  }
  const extents = copiedEffectExtentSlots(attrs.wrapEffectExtentSlots);
  if (extents !== undefined) {
    wrap.effectExtentSlots = extents;
  }
  const polygon = copiedWrapPolygon(attrs.wrapPolygon);
  if (polygon !== undefined) {
    wrap.polygon = polygon;
  }
};

/** A copy, so the model cannot share a slot record with a ProseMirror attr. */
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

/** The same copy, one carrier over. */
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

function textBoxWrapFromAttrs(attrs: TextBoxAttrs): ImageWrap | undefined {
  const hasWrapData =
    (attrs.wrapType !== undefined && attrs.wrapType !== "inline") ||
    attrs.wrapText !== undefined ||
    attrs.distTop !== undefined ||
    attrs.distBottom !== undefined ||
    attrs.distLeft !== undefined ||
    attrs.distRight !== undefined;
  if (!hasWrapData) {
    return undefined;
  }

  const wrap: ImageWrap = { type: attrs.wrapType ?? "inline" };
  if (attrs.wrapText !== undefined) {
    wrap.wrapText = attrs.wrapText;
  }
  assignWrapDistances(wrap, attrs);
  return wrap;
}

const assignUniqueParagraph = (
  paragraphs: Map<string, Paragraph | null>,
  paraId: string,
  paragraph: Paragraph,
): void => {
  const existing = paragraphs.get(paraId);
  if (!paragraphs.has(paraId) || existing === paragraph) {
    paragraphs.set(paraId, paragraph);
    return;
  }
  paragraphs.set(paraId, null);
};

const uniqueParagraphsById = (
  content: BlockContent[],
  includeTransferIds = false,
): Map<string, Paragraph | null> => {
  const paragraphs = new Map<string, Paragraph | null>();
  visitDocxParagraphs({ documentBody: { content } }, (paragraph) => {
    const { paraId } = paragraph;
    if (paraId) {
      assignUniqueParagraph(paragraphs, paraId, paragraph);
    }
    const transferId = includeTransferIds
      ? getParagraphPropertySourceTransferId(paragraph)
      : undefined;
    if (transferId) {
      assignUniqueParagraph(paragraphs, transferId, paragraph);
    }
  });
  return paragraphs;
};

const restoreParagraphPropertySource = (
  paragraph: Paragraph,
  baseParagraph: Paragraph,
): void => {
  copyParagraphPropertySource(paragraph, baseParagraph);

  const baseFormatting = baseParagraph.formatting;
  if (!baseFormatting) {
    return;
  }
  const hasIndentation =
    baseFormatting.indentLeft !== undefined ||
    baseFormatting.indentRight !== undefined ||
    baseFormatting.indentFirstLine !== undefined ||
    baseFormatting.hangingIndent !== undefined;
  if (hasIndentation) {
    const authored = paragraphFormattingWithAuthoredIndentation(baseParagraph);
    const inheritedIndentation =
      authored?.indentLeft !== baseFormatting.indentLeft ||
      authored?.indentRight !== baseFormatting.indentRight ||
      authored?.indentFirstLine !== baseFormatting.indentFirstLine ||
      authored?.hangingIndent !== baseFormatting.hangingIndent;
    if (
      inheritedIndentation &&
      canonicalJson(modelParagraphFormattingEmission(paragraph.formatting)) ===
        canonicalJson(modelParagraphFormattingEmission(authored))
    ) {
      paragraph.formatting = { ...baseFormatting };
      return;
    }
  }
  const { numPr, numPrFromStyle } = baseFormatting;
  if (numPrFromStyle == null || (numPr != null && numPr.kind !== "levelOnly")) {
    return;
  }
  if (
    canonicalJson(modelParagraphFormattingEmission(paragraph.formatting)) !==
    canonicalJson(modelParagraphFormattingEmission(baseFormatting))
  ) {
    return;
  }
  paragraph.formatting = {
    ...paragraph.formatting,
    ...(numPr === undefined ? {} : { numPr }),
    numPrFromStyle,
  };
};

const restoreParagraphPropertySources = (
  content: BlockContent[],
  baseContent: BlockContent[],
  linkedTargets: ReadonlySet<Paragraph>,
  linkedSources: ReadonlySet<Paragraph>,
): void => {
  const baseParagraphs = uniqueParagraphsById(baseContent, true);
  for (const [paraId, paragraph] of uniqueParagraphsById(content)) {
    const baseParagraph = baseParagraphs.get(paraId);
    if (
      !paragraph ||
      !baseParagraph ||
      linkedTargets.has(paragraph) ||
      linkedSources.has(baseParagraph) ||
      !getParagraphPropertySource(baseParagraph)
    ) {
      continue;
    }
    restoreParagraphPropertySource(paragraph, baseParagraph);
  }
};

const sourceValidationError = (
  code: ParagraphPropertySourceValidationCode,
  message: string,
): ParagraphPropertySourceValidationError =>
  new ParagraphPropertySourceValidationError({
    code,
    message,
  });

const validateParagraphPropertySourceTokens = (
  pmDoc: PMNode,
  baseDocument: Document,
  contract: string,
): Map<string, Paragraph> => {
  const sourceParagraphs = copyDocumentParagraphPropertySources(baseDocument);
  if (!sourceParagraphs) {
    panic("A paragraph-property source contract lost its source registry");
  }
  const currentTokens = new Set<string>();
  visitDocumentStoryParagraphs(
    baseDocument.package.document.content,
    (paragraph) => {
      const identity = inspectParagraphSourceIdentity(paragraph, baseDocument);
      switch (identity.type) {
        case "authored":
        case "capture-only":
          return;
        case "missing-token":
          throw sourceValidationError(
            "invalid_token",
            "A source-bound paragraph is missing its paragraph-property token.",
          );
        case "invalid":
          throw sourceValidationError(
            "invalid_token",
            "The source paragraph identity is invalid.",
          );
        case "durable":
          break;
        default: {
          const unhandled: never = identity;
          panic(`Unhandled paragraph source identity: ${String(unhandled)}`);
        }
      }
      const { token } = identity;
      if (!paragraphPropertySourceTokenMatchesContract(token, contract)) {
        throw sourceValidationError(
          "invalid_token",
          "The source document contains an invalid paragraph-property token.",
        );
      }
      if (!sourceParagraphs.has(token)) {
        throw sourceValidationError(
          "unknown_token",
          "The source document contains an unknown paragraph-property token.",
        );
      }
      if (currentTokens.has(token)) {
        throw sourceValidationError(
          "duplicate_token",
          "The source document contains a duplicate paragraph-property token.",
        );
      }
      currentTokens.add(token);
    },
  );

  const seen = new Set<string>();
  const validateToken = (token: unknown): void => {
    if (token === null || token === undefined) {
      return;
    }
    if (!isParagraphPropertySourceToken(token)) {
      throw sourceValidationError(
        "invalid_token",
        "A paragraph contains a malformed paragraph-property token.",
      );
    }
    if (!paragraphPropertySourceTokenMatchesContract(token, contract)) {
      throw sourceValidationError(
        "unknown_token",
        "A paragraph-property token belongs to a different source document.",
      );
    }
    if (seen.has(token)) {
      throw sourceValidationError(
        "duplicate_token",
        "A paragraph-property token is attached to more than one paragraph.",
      );
    }
    if (!sourceParagraphs.has(token)) {
      throw sourceValidationError(
        "unknown_token",
        "A paragraph-property token is not present in the source document.",
      );
    }
    seen.add(token);
  };
  const validateTableCellBinding = (
    binding: TableCellParagraphPropertySourceBinding,
  ): void => {
    switch (binding.type) {
      case "authored":
        return;
      case "source":
        validateToken(binding.token);
        return;
      default: {
        const exhaustiveBinding: never = binding;
        return exhaustiveBinding;
      }
    }
  };
  pmDoc.descendants((node) => {
    if (node.type.name === "tableCell" || node.type.name === "tableHeader") {
      const continuationCells =
        expectTableCellAttrs(node)._docxVMergeContinuationCells;
      if (continuationCells !== undefined && continuationCells !== null) {
        visitTableCellParagraphPropertySourceBindings(
          decodeTableCellParagraphSourcePayload(continuationCells),
          (binding) => validateTableCellBinding(binding),
        );
      }
      return true;
    }
    if (node.type.name !== "paragraph") {
      return true;
    }
    validateToken(getProseParagraphPropertySourceToken(node));
    return false;
  });
  return sourceParagraphs;
};

const restoreParagraphPropertySourcesByToken = (
  content: BlockContent[],
  baseParagraphs: ReadonlyMap<string, Paragraph>,
): void => {
  visitDocumentStoryParagraphs(content, (paragraph) => {
    const token = getParagraphPropertySourceToken(paragraph);
    if (!token) {
      return;
    }
    const baseParagraph = baseParagraphs.get(token);
    if (!baseParagraph) {
      panic("Validated paragraph-property token lost its source owner");
    }
    restoreParagraphPropertySource(paragraph, baseParagraph);
  });
};

type LinkedParagraphPropertySources = {
  targets: ReadonlySet<Paragraph>;
  sources: ReadonlySet<Paragraph>;
};

const restoreLinkedParagraphPropertySources = (
  content: BlockContent[],
): LinkedParagraphPropertySources => {
  const targetsBySource = new Map<Paragraph, Paragraph[]>();
  const linkedTargets = new Set<Paragraph>();
  visitDocxParagraphs({ documentBody: { content } }, (paragraph) => {
    const source = getParagraphPropertySourceCandidate(paragraph);
    if (!source) {
      return;
    }
    linkedTargets.add(paragraph);
    const targets = targetsBySource.get(source);
    if (targets) {
      targets.push(paragraph);
    } else {
      targetsBySource.set(source, [paragraph]);
    }
  });
  for (const [source, targets] of targetsBySource) {
    if (targets.length === 1) {
      const target = targets.at(0);
      if (target) {
        copyParagraphPropertyCapture(target, source);
      }
    }
  }
  return { targets: linkedTargets, sources: new Set(targetsBySource.keys()) };
};

/**
 * Whether a record the editor did not change may come back from the base
 * document by reference.
 *
 * `"none"` rebuilds every record out of ProseMirror, which is what folio does
 * today. `"matched"` is the merge against a matched base record; it is declared
 * here because the measurement that tells the two apart has to exist before the
 * merge does, and it panics until it is implemented. An accepted-but-inert
 * value would let a caller believe it had asked for a merge and get a rebuild.
 */
export type ProjectionReuse = "none" | "matched";

/** How the conversion treats records the editor did not change. */
export type FromProseDocOptions = {
  /**
   * The stylesheet authority used to construct the projection. With a parsed package,
   * package source uses its captured definitions; edits to live package.styles do not
   * alter existing definitions. Captured definitions are deeply frozen and shared;
   * package-source saves append live definitions for IDs missing from the capture.
   * Supplied sources follow the same addition rule and must match existing definitions
   * and document defaults. Clone frozen definitions once when authoring a mutable copy.
   * If the parsed package had no styles part, all live definitions are additions.
   */
  stylesheetSource:
    { type: "package" } | { type: "supplied"; styles: StyleDefinitions };
  /** Defaults to `"none"`, the only value implemented. */
  reuse?: ProjectionReuse;
};

type SaveStylesheetDivergence =
  | { type: "style"; styleId: string }
  | { type: "docDefaults" }
  | { type: "sourceUnavailable" };

const SaveStylesheetSourceMismatchBase: TaggedErrorClass<"SaveStylesheetSourceMismatch"> =
  TaggedError("SaveStylesheetSourceMismatch");

class SaveStylesheetSourceMismatch extends SaveStylesheetSourceMismatchBase<{
  message: string;
  divergences: readonly SaveStylesheetDivergence[];
}> {}

const parsedPackageStyles = (
  document: Document,
  liveStyles?: StyleDefinitions,
) => {
  const source = getDocumentSourceStyles(document, liveStyles);
  switch (source.type) {
    case "captured": {
      if (source.styles !== undefined && source.additions.length === 0)
        return source.styles;
      const addedIds = new Set<string>();
      for (const addition of source.additions) {
        if (addedIds.has(addition.styleId)) {
          throw new SaveStylesheetSourceMismatch({
            message: `Duplicate added style ID: ${addition.styleId}.`,
            divergences: [{ type: "style", styleId: addition.styleId }],
          });
        }
        addedIds.add(addition.styleId);
      }
      if (source.styles === undefined)
        return liveStyles === undefined
          ? undefined
          : structuredClone(liveStyles);
      return {
        ...source.styles,
        styles: [...source.styles.styles, ...structuredClone(source.additions)],
      };
    }
    case "missing":
    case "mismatch":
      throw new SaveStylesheetSourceMismatch({
        message: "The parsed package stylesheet source is unavailable.",
        divergences: [{ type: "sourceUnavailable" }],
      });
    default: {
      const unreachable: never = source;
      return panic(
        `Unexpected stylesheet source capture: ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

const assertSuppliedStylesMatchSource = (
  styles: StyleDefinitions,
  baseDocument: Document | undefined,
) => {
  if (!baseDocument?.originalBuffer) return;
  const sourceStyles = parsedPackageStyles(baseDocument);
  // Without a source styles part the saver materializes the full supplied stylesheet.
  if (!sourceStyles) return;
  const suppliedById = new Map(
    styles.styles.map((style) => [style.styleId, style]),
  );
  const sourceById = new Map(
    sourceStyles.styles.map((style) => [style.styleId, style]),
  );
  const divergentIds = new Set<string>();
  for (const style of sourceStyles.styles) {
    if (canonicalJson(style) !== canonicalJson(suppliedById.get(style.styleId)))
      divergentIds.add(style.styleId);
  }
  // The append-only writer emits the first new definition for an id.
  // The resolver must not select a different later definition for that same id.
  for (const style of styles.styles) {
    if (canonicalJson(style) !== canonicalJson(suppliedById.get(style.styleId)))
      divergentIds.add(style.styleId);
  }
  const persistedStyles = {
    ...sourceStyles,
    styles: [
      ...sourceStyles.styles,
      ...styles.styles.filter(({ styleId }) => !sourceById.has(styleId)),
    ],
  };
  const suppliedResolver = createStyleEngine(styles);
  const persistedResolver = createStyleEngine(persistedStyles);
  for (const [supplied, persisted] of [
    [
      suppliedResolver.getDefaultParagraphStyle(),
      persistedResolver.getDefaultParagraphStyle(),
    ],
    [
      suppliedResolver.getDefaultCharacterStyle(),
      persistedResolver.getDefaultCharacterStyle(),
    ],
    [
      suppliedResolver.getDefaultTableStyle(),
      persistedResolver.getDefaultTableStyle(),
    ],
  ]) {
    if (supplied?.styleId === persisted?.styleId) continue;
    if (supplied) divergentIds.add(supplied.styleId);
    if (persisted) divergentIds.add(persisted.styleId);
  }
  const divergences: SaveStylesheetDivergence[] = [];
  for (const styleId of divergentIds)
    divergences.push({ type: "style", styleId });
  if (
    canonicalJson(styles.docDefaults) !==
    canonicalJson(sourceStyles.docDefaults)
  )
    divergences.push({ type: "docDefaults" });
  if (divergences.length === 0) return;
  throw new SaveStylesheetSourceMismatch({
    message: `Supplied stylesheet differs from the parsed package: ${[
      ...divergentIds,
      ...(divergences.some(({ type }) => type === "docDefaults")
        ? ["docDefaults"]
        : []),
    ].join(", ")}.`,
    divergences,
  });
};

const saveStylesheet = (
  source: FromProseDocOptions["stylesheetSource"],
  baseDocument: Document | undefined,
) => {
  switch (source.type) {
    case "package": {
      if (!baseDocument?.originalBuffer) return baseDocument?.package.styles;
      return parsedPackageStyles(baseDocument, baseDocument.package.styles);
    }
    case "supplied":
      assertSuppliedStylesMatchSource(source.styles, baseDocument);
      return source.styles;
    default: {
      const unreachable: never = source;
      return panic(
        `Unexpected stylesheet source: ${JSON.stringify(unreachable)}`,
      );
    }
  }
};

const MissingSaveStylesheetBase: TaggedErrorClass<"MissingSaveStylesheet"> =
  TaggedError("MissingSaveStylesheet");

class MissingSaveStylesheet extends MissingSaveStylesheetBase<{
  message: string;
}> {}

type SaveStylesheetAvailabilityOptions = {
  pmDoc: PMNode;
  styles: StyleDefinitions | undefined;
  baseDocument: Document | undefined;
  stylesheetSource: FromProseDocOptions["stylesheetSource"];
};

const assertSaveStylesheetAvailable = ({
  pmDoc,
  styles,
  baseDocument,
  stylesheetSource,
}: SaveStylesheetAvailabilityOptions) => {
  if (styles !== undefined) return;
  // A concrete package's missing styles part is authoritative absence, not
  // missing authority. Unknown references do not create inherited formatting.
  if (stylesheetSource.type === "package" && baseDocument !== undefined) return;
  pmDoc.descendants((node) => {
    const referencedStyle = (() => {
      switch (node.type.name) {
        case "paragraph": {
          const attrs = expectParagraphAttrs(node);
          return (
            attrs.styleId ?? attrs._originalFormatting?.runProperties?.styleId
          );
        }
        case "table":
          return expectTableAttrs(node).styleId;
        default:
          return undefined;
      }
    })();
    if (
      referencedStyle != null ||
      node.marks.some(({ type }) => type.name === "characterStyle")
    )
      throw new MissingSaveStylesheet({
        message:
          "Saving style-dependent content requires its authoritative stylesheet.",
      });
  });
};

/** Convert a ProseMirror document to the document model. */
export function fromProseDoc(
  pmDoc: PMNode,
  baseDocument: Document | undefined,
  { stylesheetSource, reuse = "none" }: FromProseDocOptions,
): Document {
  recordDocumentBuilt("conversion");
  assertNoteReferenceOccurrences(pmDoc);
  switch (reuse) {
    case "none": {
      break;
    }
    case "matched": {
      panic('fromProseDoc: reuse "matched" is not implemented');
    }
    default: {
      const unhandled: never = reuse;
      panic(`fromProseDoc: unhandled reuse ${String(unhandled)}`);
    }
  }

  assertValidProseMirrorDocument(
    pmDoc,
    "Cannot convert invalid ProseMirror document to DOCX model",
  );

  const baseContract = baseDocument
    ? getDocumentParagraphPropertySourceContract(baseDocument)
    : undefined;
  const proseContractAttribute =
    pmDoc.attrs[PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR];
  const proseContract = getProseDocumentParagraphPropertySourceContract(pmDoc);
  const proseCarriesInvalidContract =
    proseContractAttribute !== null &&
    proseContractAttribute !== undefined &&
    proseContract === null;
  if (proseCarriesInvalidContract || (baseContract ?? null) !== proseContract) {
    throw sourceValidationError(
      "contract_mismatch",
      "The ProseMirror document does not match its paragraph-property source document.",
    );
  }
  const tokenSources =
    baseContract && proseContract && baseDocument
      ? validateParagraphPropertySourceTokens(pmDoc, baseDocument, baseContract)
      : null;

  const styles = saveStylesheet(stylesheetSource, baseDocument);
  assertSaveStylesheetAvailable({
    pmDoc,
    styles,
    baseDocument,
    stylesheetSource,
  });

  // Match the reader's empty-styles resolver when the source has no styles part.
  const blocks = extractBlocks(pmDoc, "resolve", createStyleEngine(styles));
  joinCommentRangesAcrossParagraphs(blocks);
  joinBookmarkRangesAcrossParagraphs(blocks);
  linkMergePropertyChanges(blocks);
  completeCommentReferences(blocks);
  const linkedSources = restoreLinkedParagraphPropertySources(blocks);
  if (tokenSources) {
    restoreParagraphPropertySourcesByToken(blocks, tokenSources);
  } else if (baseDocument) {
    restoreParagraphPropertySources(
      blocks,
      baseDocument.package.document.content,
      linkedSources.targets,
      linkedSources.sources,
    );
  }
  visitDocxParagraphs({ documentBody: { content: blocks } }, (paragraph) => {
    if (finalizeParagraphFormatting(paragraph.formatting) === undefined) {
      delete paragraph.formatting;
    }
  });

  // Preserve section properties (margins, headers, footers) from base document
  const documentBody: DocumentBody = { content: blocks };
  if (baseDocument?.package.document.background) {
    documentBody.background = baseDocument.package.document.background;
  }
  if (baseDocument?.package.document.finalSectionProperties) {
    documentBody.finalSectionProperties =
      baseDocument.package.document.finalSectionProperties;
  }
  if (baseDocument?.package.document.sections) {
    documentBody.sections = buildSections(
      blocks,
      documentBody.finalSectionProperties,
    );
  }
  if (baseDocument?.package.document.comments) {
    setDocumentBodyComments(
      documentBody,
      baseDocument.package.document.comments,
    );
  }

  // A list command that found no instance of its kind defined one on the
  // paragraphs it numbered; the package's numbering part has to hold it.
  const numbering = completeNumberingForDoc(
    baseDocument?.package.numbering,
    pmDoc,
  );

  // If we have a base document, preserve its package structure
  if (baseDocument) {
    const updatedDocument: Document = {
      ...baseDocument,
      package: {
        ...baseDocument.package,
        document: documentBody,
        styles,
        ...(numbering ? { numbering } : {}),
      },
    };
    const projectedCommentIds = new Set<number>();
    pmDoc.descendants((node) => {
      for (const commentId of getCommentMarkIds(node.marks))
        projectedCommentIds.add(commentId);
    });
    const comments = survivingComments(updatedDocument, projectedCommentIds);
    const keptIds = new Set(comments.map(({ id }) => id));
    const retiredIds = new Set(
      (updatedDocument.package.document.comments ?? [])
        .filter(({ id }) => !keptIds.has(id))
        .map(({ id }) => id),
    );
    if (retiredIds.size > 0) {
      updatedDocument.package.document.content = removeCommentMarkers(
        updatedDocument.package.document.content,
        retiredIds,
      );
      setDocumentBodyComments(updatedDocument.package.document, comments);
    }
    copyDocumentParagraphPropertySourceContract(updatedDocument, baseDocument);
    return updatedDocument;
  }

  // Create a minimal document structure. It becomes its own base, so the
  // markup its images hold is what an edit may restore.
  return {
    package: {
      readerCaptures: readerCapturesOf({
        document: documentBody,
        headers: undefined,
        footers: undefined,
        footnotes: undefined,
        endnotes: undefined,
      }),
      document: documentBody,
      ...(styles ? { styles } : {}),
      ...(numbering ? { numbering } : {}),
    },
  };
}

const isSuggestedMark = (mark: Mark): boolean =>
  mark.attrs["provenance"] === "suggested";

const hasSuggestedInsertion = (marks: readonly Mark[]): boolean =>
  marks.some((mark) => mark.type.name === "insertion" && isSuggestedMark(mark));

/**
 * A comment a pending suggestion proposes: it has no range in the file until
 * the suggestion is accepted, so the save's orphan pruning leaves it out too.
 */
const isSuggestedCommentMark = (mark: Mark): boolean =>
  mark.type.name === "comment" &&
  typeof mark.attrs["suggestionId"] === "string";

/**
 * Compute the mark set an inline node should keep once its suggested tracked
 * changes and proposed comments are stripped. Suggested deletions are dropped so their text survives
 * as plain content; a suggested `runPropertyChange` is dropped and the run's
 * live formatting is reverted to the recorded `previousFormatting`.
 *
 * Returns the input array unchanged when there is nothing to strip so callers
 * can skip rebuilding the node.
 */
function stripSuggestedInlineMarks(
  marks: readonly Mark[],
  readFormattingContext: () => RunFormattingContext,
): readonly Mark[] {
  const hasSuggestedDeletion = marks.some(
    (mark) => mark.type.name === "deletion" && isSuggestedMark(mark),
  );
  const suggestedRunPropertyChange = marks.find(
    (mark) => mark.type.name === "runPropertyChange" && isSuggestedMark(mark),
  );
  const hasSuggestedComment = marks.some(isSuggestedCommentMark);
  if (
    !hasSuggestedDeletion &&
    !suggestedRunPropertyChange &&
    !hasSuggestedComment
  ) {
    return marks;
  }

  let next: readonly Mark[] = marks.filter(
    (mark) =>
      !(
        ((mark.type.name === "deletion" ||
          mark.type.name === "runPropertyChange") &&
          isSuggestedMark(mark)) ||
        isSuggestedCommentMark(mark)
      ),
  );

  if (suggestedRunPropertyChange) {
    const { baseParagraphFormatting, inheritedFormatting, styleResolver } =
      readFormattingContext();
    const previousFormatting = expectRunPropertyChangeMarkAttrs(
      suggestedRunPropertyChange,
    ).changes.at(0)?.previousFormatting;
    const characterStyleMark = marks.find(
      ({ type }) => type.name === "characterStyle",
    );
    const characterStyleAttrs = characterStyleMark
      ? expectCharacterStyleMarkAttrs(characterStyleMark)
      : undefined;
    const preservedCharacterStyleAttrs =
      previousFormatting?.styleId !== undefined &&
      characterStyleAttrs?.styleId === previousFormatting.styleId
        ? characterStyleAttrs
        : undefined;
    const paragraphFormatting = paragraphFormattingForRun({
      marks,
      context: {
        baseParagraphFormatting,
        paragraphFormatting: inheritedFormatting,
      },
    });
    const styleFormatting = preservedCharacterStyleAttrs
      ? resolveEffectiveRunStyleFormatting({
          marks,
          paragraphFormatting,
          styleResolver,
        })
      : paragraphFormatting;
    const effectivePreviousFormatting = mergeTextFormatting(
      styleFormatting,
      previousFormatting,
    );
    next = next.filter(
      (mark) => !RUN_FORMATTING_MARK_NAMES.has(mark.type.name),
    );
    for (const restored of textFormattingToMarks(
      effectivePreviousFormatting,
      suggestedRunPropertyChange.type.schema,
      {
        overrideFormatting: previousFormatting,
        directFormatting: previousFormatting,
      },
    )) {
      next = restored.addToSet(next);
    }
    if (previousFormatting?.styleId) {
      const characterStyle =
        suggestedRunPropertyChange.type.schema.marks["characterStyle"];
      if (characterStyle) {
        next = characterStyle
          .create(
            preservedCharacterStyleAttrs ?? {
              styleId: previousFormatting.styleId,
            },
          )
          .addToSet(next);
      }
    }
  }

  return next;
}

/** A paragraph's attrs without its suggested property changes, or `null` when it has none. */
function stripSuggestedParagraphPropertyChanges(
  node: PMNode,
): Record<string, unknown> | null {
  const propertyChanges = expectParagraphAttrs(node)._propertyChanges;
  if (!Array.isArray(propertyChanges)) {
    return null;
  }
  if (!propertyChanges.some(({ info }) => info.provenance === "suggested")) {
    return null;
  }
  const removal = removeParagraphPropertyChanges(
    propertyChanges,
    ({ info }) => info.provenance === "suggested",
  );
  if (removal.type === "unchanged") {
    return null;
  }
  const nextAttrs: Record<string, unknown> = {
    ...node.attrs,
    _propertyChanges: removal.remaining.length > 0 ? removal.remaining : null,
  };
  // Only a trailing run of suggestions determines the live pPr. Suggested
  // changes before a retained tracked entry instead rewrite that entry's
  // previous snapshot above, so removing the proposal cannot overwrite the
  // later authored state.
  if (removal.type === "restore-previous") {
    Object.assign(
      nextAttrs,
      paragraphRejectAttrPatch(removal.previousFormatting),
    );
    nextAttrs["_originalFormatting"] = paragraphRejectOriginalFormatting(
      removal.previousFormatting,
      nextAttrs["_originalFormatting"],
    );
  }
  return nextAttrs;
}

/**
 * Compute the node attrs a block/structural node keeps once its suggested
 * revision markers are neutralized. Returns `null` when nothing changes.
 *
 * - a suggested `trDel` / `cellMarker` (insertion or deletion) or paragraph
 *   mark revision (`pPrMark`) is cleared so the node serializes as though the
 *   proposed change never happened;
 *   merge markers never carry suggestion provenance (structurally excluded);
 * - suggested INSERT markers are handled by the caller, which drops the whole
 *   node instead of clearing an attr.
 *
 * Reads go through the typed attr readers (adapter-boundary convention).
 */
function stripSuggestedNodeAttrs(node: PMNode): Record<string, unknown> | null {
  const isSuggested = (info: object): boolean =>
    "provenance" in info && info.provenance === "suggested";
  const name = node.type.name;
  if (name === "paragraph") {
    const stripped = stripSuggestedParagraphPropertyChanges(node);
    // A suggested paragraph-mark revision (the join a suggested block
    // deletion proposes) is a proposal like any other: the paragraph keeps
    // its break until the suggestion is accepted.
    // The applier stamps the provenance onto the mark's info at run time; the
    // model type of that info does not declare it.
    const mark = expectParagraphAttrs(node).pPrMark;
    if (mark && isSuggested(mark.info)) {
      return { ...(stripped ?? node.attrs), pPrMark: null };
    }
    // A suggested deletion of an added break goes; the insertion stays.
    if (mark?.deletion && isSuggested(mark.deletion.info)) {
      const { deletion: _suggested, ...added } = mark;
      return { ...(stripped ?? node.attrs), pPrMark: added };
    }
    return stripped;
  }
  if (name === "tableRow") {
    const rowAttrs = expectTableRowAttrs(node);
    if (rowAttrs.trDel?.provenance === "suggested") {
      return { ...rowAttrs, trDel: null };
    }
    return null;
  }
  if (name === "tableCell" || name === "tableHeader") {
    const cellAttrs = expectTableCellAttrs(node);
    const marker = cellAttrs.cellMarker;
    if (
      marker &&
      marker.kind !== "merge" &&
      marker.info.provenance === "suggested"
    ) {
      return { ...cellAttrs, cellMarker: null };
    }
  }
  if (name === "blockCustomXml") {
    const attrs = expectBlockCustomXmlAttrs(node);
    if (
      attrs.deletion !== undefined &&
      attrs.deletion !== null &&
      isSuggested(attrs.deletion.info)
    )
      return { ...attrs, deletion: null };
  }
  return null;
}

/**
 * Whether a block/structural node is a suggested whole-node INSERT and must be
 * dropped from serialization entirely (paragraph, table, row, or column cell).
 */
function isSuggestedInsertedNode(node: PMNode): boolean {
  const name = node.type.name;
  if (name === "paragraph") {
    return expectParagraphAttrs(node)._suggestedInsert != null;
  }
  if (name === "table") {
    return expectTableAttrs(node)._suggestedInsert != null;
  }
  if (name === "tableRow") {
    return expectTableRowAttrs(node).trIns?.provenance === "suggested";
  }
  if (name === "tableCell" || name === "tableHeader") {
    const marker = expectTableCellAttrs(node).cellMarker;
    return marker?.kind === "ins" && marker.info.provenance === "suggested";
  }
  return false;
}

const savedParagraphRunStyleContext = (
  paragraph: PMNode,
  styleResolver?: RunStyleResolver | null,
) => {
  const context = paragraphRunStyleContext(paragraph, styleResolver);
  if (paragraph.content.size === 0) return context;
  const attrs = expectParagraphAttrs(paragraph);
  const source = resolveParagraphInheritedRunFormatting({
    styleId: attrs.styleId,
    styleResolver,
    tableRunFormatting: attrs._tableRunFormatting,
  });
  // Caret defaults (an empty paragraph's mark formatting) may carry formatting
  // into typed text without emitting paragraph properties. Only the style
  // cascade lets a saved run inherit: what the caret lent is written direct.
  return { ...context, paragraphFormatting: source.inheritedFormatting };
};

/**
 * Recursively rewrite a ProseMirror node tree, removing every suggested
 * tracked change. Returns `null` when the node itself must be dropped: a
 * suggested-inserted inline node, or a suggested-inserted block/row/cell.
 * Surviving block nodes are rebuilt with their suggested delete/merge markers
 * cleared and their children stripped.
 */
function mapSuggestionStrippedNode(
  node: PMNode,
  readFormattingContext: () => RunFormattingContext,
  styleEngine: StyleEngine | null,
): PMNode | PMNode[] | null {
  if (node.isInline) {
    if (hasSuggestedInsertion(node.marks)) {
      return null;
    }
    const marks = stripSuggestedInlineMarks(node.marks, readFormattingContext);
    return marks === node.marks ? node : node.mark(marks);
  }

  if (isSuggestedInsertedNode(node)) {
    return null;
  }

  const nextAttrs = stripSuggestedNodeAttrs(node);
  const unwrapCustomXml =
    node.type.name === "blockCustomXml" &&
    (() => {
      const insertion = expectBlockCustomXmlAttrs(node).insertion;
      return (
        insertion !== undefined &&
        insertion !== null &&
        "provenance" in insertion.info &&
        insertion.info.provenance === "suggested"
      );
    })();
  const children: PMNode[] = [];
  let changed = nextAttrs !== null;
  // Ordinary paragraphs need no style resolution during suggestion stripping.
  // Resolve this context only when a run-property suggestion needs reconstruction.
  let resolvedChildContext: RunFormattingContext | undefined;
  const readChildFormattingContext =
    node.type.name === "paragraph"
      ? () => {
          if (resolvedChildContext) return resolvedChildContext;
          const { styleResolver } = readFormattingContext();
          const paragraphStyleContext = savedParagraphRunStyleContext(
            node,
            styleResolver,
          );
          resolvedChildContext = {
            baseParagraphFormatting:
              paragraphStyleContext.baseParagraphFormatting,
            inheritedFormatting: paragraphStyleContext.paragraphFormatting,
            styleResolver,
          };
          return resolvedChildContext;
        }
      : readFormattingContext;
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    const mapped = mapSuggestionStrippedNode(
      child,
      readChildFormattingContext,
      styleEngine,
    );
    if (mapped === null) {
      changed = true;
      return;
    }
    if (Array.isArray(mapped)) {
      changed = true;
      children.push(...mapped);
      return;
    }
    if (mapped !== child) {
      changed = true;
    }
    children.push(mapped);
  });
  if (unwrapCustomXml) {
    const { _originallyEmpty } = expectBlockCustomXmlAttrs(node);
    if (_originallyEmpty === true) {
      const innerDoc = node.type.schema.node("doc", null, children);
      if (
        isStillSyntheticFiller(extractBlocks(innerDoc, "inherit", styleEngine))
      )
        return [];
    }
    return children;
  }
  if (!changed) {
    return node;
  }
  const content = Fragment.fromArray(children);
  return recreateProseNodeWithParagraphPropertySource(node, {
    ...(nextAttrs === null ? {} : { attrs: nextAttrs }),
    content,
  });
}

/**
 * Strip suggested (AI-proposed) tracked changes from a document so it
 * serializes as though the suggestion never happened. See the call site in
 * {@link extractBlocks} for why this is the sole serialization boundary.
 */
function stripSuggestedProvenance(
  doc: PMNode,
  styleResolver: StyleEngine | null,
): PMNode {
  const stripped = mapSuggestionStrippedNode(
    doc,
    () => ({
      baseParagraphFormatting: undefined,
      inheritedFormatting: undefined,
      styleResolver,
    }),
    styleResolver,
  );
  return stripped === null || Array.isArray(stripped) ? doc : stripped;
}

/**
 * Extract block content (paragraphs, tables, block SDTs) from a ProseMirror
 * document.
 */
type RefResolutionMode = "resolve" | "inherit";

function materializeNumberedRefValues(doc: PMNode): PMNode {
  const results = resolveNumberedRefFields(doc);
  if (results.size === 0) {
    return doc;
  }
  const visit = (node: PMNode): PMNode => {
    if (node.type.name === "field" || node.type.name === "structuredField") {
      const displayText = results.get(node);
      if (displayText !== undefined) {
        return recreateProseNodeWithParagraphPropertySource(node, {
          attrs: { ...node.attrs, displayText },
        });
      }
      return node;
    }
    if (node.childCount === 0) {
      return node;
    }
    const children: PMNode[] = [];
    let changed = false;
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    node.forEach((child) => {
      const mappedChild = visit(child);
      children.push(mappedChild);
      changed ||= mappedChild !== child;
    });
    return changed
      ? recreateProseNodeWithParagraphPropertySource(node, {
          content: Fragment.fromArray(children),
        })
      : node;
  };
  return visit(doc);
}

function extractBlocks(
  inputDoc: PMNode,
  refResolution: RefResolutionMode = "resolve",
  styleResolver: StyleEngine | null = null,
): BlockContent[] {
  // CLASS GUARD: every serialization path (export, copy, header/footer
  // conversion, previews) funnels through `extractBlocks`. Stripping suggested
  // provenance here — with no opt-out — makes it structurally impossible for an
  // AI-proposed edit to reach OOXML output before a human accepts it.
  const strippedDoc = stripSuggestedProvenance(inputDoc, styleResolver);
  const pmDoc =
    refResolution === "resolve"
      ? materializeNumberedRefValues(strippedDoc)
      : strippedDoc;
  const blocks: BlockContent[] = [];
  const textBoxAnchorMarkers = new Map<string, Run>();
  const documentCounts = buildDocumentTrackedChangeCounts(pmDoc);
  let pendingPageBreaks = 0;
  let previousStandaloneTextBox: PreviousStandaloneTextBox | null = null;

  const flushPendingPageBreaks = (): void => {
    for (let index = 0; index < pendingPageBreaks; index += 1) {
      blocks.push(createPageBreakParagraph());
    }
    pendingPageBreaks = 0;
  };
  const appendPendingPageBreaksToPreviousParagraph = (): boolean => {
    const previousBlock = blocks.at(-1);
    if (previousBlock?.type !== "paragraph") {
      return false;
    }
    appendPageBreaks(previousBlock, pendingPageBreaks);
    pendingPageBreaks = 0;
    return true;
  };

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  pmDoc.forEach((node) => {
    if (node.type.name === "pageBreak") {
      pendingPageBreaks += 1;
      previousStandaloneTextBox = null;
      return;
    }

    if (node.type.name === "paragraph") {
      const paragraph = convertPMParagraph(
        node,
        documentCounts,
        textBoxAnchorMarkers,
        styleResolver,
      );
      prependPageBreaks(paragraph, pendingPageBreaks);
      pendingPageBreaks = 0;
      blocks.push(paragraph);
      previousStandaloneTextBox = null;
    } else if (node.type.name === "table") {
      if (
        pendingPageBreaks > 0 &&
        !appendPendingPageBreaksToPreviousParagraph()
      ) {
        flushPendingPageBreaks();
      }
      blocks.push(convertPMTable(node, documentCounts, styleResolver));
      previousStandaloneTextBox = null;
    } else if (node.type.name === "textBox") {
      previousStandaloneTextBox = appendTextBoxBlock(blocks, node, {
        pendingPageBreaks,
        previousStandaloneTextBox,
        textBoxAnchorMarkers,
        styleResolver,
      });
      pendingPageBreaks = 0;
    } else if (node.type.name === "blockSdt") {
      if (
        pendingPageBreaks > 0 &&
        !appendPendingPageBreaksToPreviousParagraph()
      ) {
        flushPendingPageBreaks();
      }
      blocks.push(convertPMBlockSdt(node, styleResolver));
      previousStandaloneTextBox = null;
    } else if (node.type.name === "blockCustomXml") {
      blocks.push(convertPMBlockCustomXml(node, styleResolver));
      previousStandaloneTextBox = null;
    } else if (node.type.name === "preservedBlock") {
      const { xml, readerText } = expectPreservedBlockAttrs(node);
      blocks.push({
        type: "preservedBlock",
        xml,
        ...(readerText === undefined ? {} : { readerText }),
      });
      previousStandaloneTextBox = null;
    } else if (node.type.name === "blockBookmarkBoundary") {
      blocks.push(blockBookmarkMarker(node));
      previousStandaloneTextBox = null;
    } else if (node.type.name === "blockMoveRangeBoundary") {
      blocks.push({ ...expectMoveRangeBoundaryAttrs(node) });
      previousStandaloneTextBox = null;
    } else if (node.type.name === "blockCommentRangeBoundary") {
      blocks.push({ ...expectCommentRangeBoundaryAttrs(node).marker });
      previousStandaloneTextBox = null;
    }
  });

  if (pendingPageBreaks > 0 && !appendPendingPageBreaksToPreviousParagraph()) {
    flushPendingPageBreaks();
  }

  removeUnresolvedTextBoxAnchors(blocks, textBoxAnchorMarkers);
  keepOneRecordCarriedByIdentity(blocks);
  keepTheSectionBreakOnTheLastParagraphThatCarriesIt(blocks);

  return blocks;
}

/**
 * What an authored element carried follows its record, and only it.
 *
 * Two things ride a node's attrs by reference rather than by value: the
 * attribute remainder (`w:rsidR` and its family) and the ordered verbatim sink
 * (the markup a container held beside its modelled children). ProseMirror
 * copies a node's attrs when a command splits or duplicates it, so pressing
 * Enter in the middle of a paragraph produces two nodes holding the *same*
 * remainder array, and copying a table produces two tables holding the same
 * sink. Writing either back on both is a claim the author did not make:
 * `w:rsidR` says which editing session wrote this paragraph, and a second copy
 * of a `w:bookmarkEnd` is a bookmark boundary nobody wrote. The rule is that
 * the record that comes first in document order keeps what was authored, and
 * the other is a new record with none — the same answer a record the editor
 * created from scratch gets.
 *
 * Reference identity is what tells the two cases apart, and it is exact: two
 * records that each parsed their own children and attributes hold different
 * objects however equal their contents, and only a copy made by the editor
 * shares one.
 *
 * The rule holds per block container or it does not hold: a walk that reaches
 * the body, a cell and an `w:sdt` but not a text box leaves the records inside
 * one free to claim an authored revision session each. `visitBlockTreeRecords`
 * is the one traversal, and it is exhaustive over the block union.
 */
const keepOneRecordCarriedByIdentity = (
  blocks: readonly BlockContent[],
): void => {
  const seen = new WeakSet<object>();

  /** Whether this object is the authored one rather than a copy's reference. */
  const isAuthored = (value: object | undefined): boolean => {
    if (value === undefined) {
      return true;
    }
    if (seen.has(value)) {
      return false;
    }
    seen.add(value);
    return true;
  };

  const keepFirst = (record: {
    preservedAttributes?: PreservedAttribute[];
    bookmarks?: PositionedBookmarkMarker[];
    moveRangeMarkers?: TableRow["moveRangeMarkers"];
    preserved?: PreservedMarkup;
  }): void => {
    if (!isAuthored(record.preservedAttributes)) {
      delete record.preservedAttributes;
    }
    if (!isAuthored(record.bookmarks)) {
      delete record.bookmarks;
    }
    if (!isAuthored(record.moveRangeMarkers)) {
      delete record.moveRangeMarkers;
    }
    if (!isAuthored(record.preserved)) {
      delete record.preserved;
    }
  };

  visitBlockTreeRecords(blocks, (record) => {
    keepFirst(record);
    return BLOCK_TREE_DESCENT.descend;
  });
};

/**
 * The section break belongs to the last paragraph that carries it.
 *
 * A `w:sectPr` inside a `w:pPr` says "the section ends at this paragraph's
 * mark". ProseMirror copies a node's attrs when a command splits it, so
 * pressing Enter inside a section-ending paragraph produces two nodes over the
 * *same* `_sectionProperties` object; writing it back on both ends the section
 * twice. The document gains a section nobody added, and its `w:sectPr` repeats
 * the `w:rsidSect` of the real one, so the copy also claims that section's
 * revision history. On a split the trailing half is the half that still ends
 * the section, and the leading half becomes an ordinary paragraph — Word's own
 * rule, and the exact opposite of the remainder's, which stays with the
 * authored half above.
 *
 * The rule lives on the from-leg rather than in the split commands because the
 * commands cannot be enumerated: Enter, a paste that lands several paragraphs
 * in a section-ending one, an AI edit and a tracked-change resolution each
 * split a paragraph by their own route, and a split merged in from another
 * client reaches no local command at all. Every route arrives here.
 *
 * Reference identity is what tells a copy from a second authored break, and it
 * is exact: two paragraphs that each parsed their own `w:sectPr` hold
 * different objects however equal their contents, and only a copy made by the
 * editor shares one. The projection passes the object through by reference and
 * never clones it, which is what keeps that signal alive.
 */
const keepTheSectionBreakOnTheLastParagraphThatCarriesIt = (
  blocks: readonly BlockContent[],
): void => {
  const lastCarrier = new Map<SectionProperties, Paragraph>();
  visitBlockTreeRecords(blocks, (record) => {
    if (record.type !== "paragraph" || record.sectionProperties === undefined) {
      return BLOCK_TREE_DESCENT.descend;
    }
    const earlier = lastCarrier.get(record.sectionProperties);
    if (earlier) {
      delete earlier.sectionProperties;
    }
    lastCarrier.set(record.sectionProperties, record);
    return BLOCK_TREE_DESCENT.descend;
  });
};

type AppendTextBoxBlockOptions = {
  pendingPageBreaks: number;
  previousStandaloneTextBox: PreviousStandaloneTextBox | null;
  textBoxAnchorMarkers: Map<string, Run>;
  styleResolver: StyleEngine | null;
};

type PreviousStandaloneTextBox = {
  paragraph: Paragraph;
  groupId: string;
};

/**
 * A bookmark marker standing between two blocks, back in the model.
 *
 * The node's place in the document is the whole of its position, so nothing is
 * read off it but the marker's own attributes.
 */
function blockBookmarkMarker(node: PMNode): BookmarkStart | BookmarkEnd {
  return bookmarkMarkerFromAttrs(expectBookmarkBoundaryAttrs(node));
}

function convertPMBlockSdt(
  node: PMNode,
  styleResolver: StyleEngine | null,
): BlockSdt {
  const attrs = expectBlockSdtAttrs(node);
  const properties: SdtProperties = { sdtType: attrs.sdtType };
  if (attrs.alias) {
    properties.alias = attrs.alias;
  }
  if (attrs.tag) {
    properties.tag = attrs.tag;
  }
  if (typeof attrs.id === "number") {
    properties.id = attrs.id;
  }
  if (attrs.lock) {
    properties.lock = attrs.lock;
  }
  if (attrs.placeholder) {
    properties.placeholder = attrs.placeholder;
  }
  // Preserve the explicit boolean — including `false`. When the widget
  // / editor-ref path fills a placeholder-bearing control,
  // `replaceBlockSdtChildren` sets `showingPlaceholder: false` so the
  // serializer's `reconcileRawSdtPr` knows to remove the source DOCX's
  // `<w:showingPlcHdr/>`. A truthy-only check (the prior shape) would
  // drop that `false` and the saved file would keep marking the
  // newly filled body as placeholder text.
  if (attrs.showingPlaceholder !== undefined) {
    properties.showingPlaceholder = attrs.showingPlaceholder;
  }
  if (attrs.dateFormat) {
    properties.dateFormat = attrs.dateFormat;
  }
  if (attrs.dateValueISO) {
    properties.dateValueISO = attrs.dateValueISO;
  }
  if (attrs.listItems) {
    properties.listItems = decodeSdtListItems(attrs.listItems);
  }
  if (typeof attrs.dropdownLastValue === "string") {
    properties.dropdownLastValue = attrs.dropdownLastValue;
  }
  if (typeof attrs.checked === "boolean") {
    properties.checked = attrs.checked;
  }
  if (attrs._preserved) {
    properties.preserved = attrs._preserved;
  }
  if (attrs.rawEndPropertiesXml) {
    properties.rawEndPropertiesXml = attrs.rawEndPropertiesXml;
  }
  if (attrs.endProperties) {
    properties.endProperties = attrs.endProperties;
  }
  if (attrs.rawSdtChildrenBeforeContent) {
    properties.rawSdtChildrenBeforeContent = attrs.rawSdtChildrenBeforeContent;
  }
  if (attrs.rawSdtChildrenAfterContent) {
    properties.rawSdtChildrenAfterContent = attrs.rawSdtChildrenAfterContent;
  }

  // Recursively materialize children. PM `blockSdt` content is `block+`, so a
  // mini-doc node is a convenient way to reuse extractBlocks.
  const innerDoc = node.type.schema.node("doc", null, node.content);
  const extracted = extractBlocks(innerDoc, "inherit", styleResolver);

  // `toProseDoc` inserts a synthetic filler paragraph into any blockSdt
  // whose source had an empty `<w:sdtContent/>` and stamps the
  // `_originallyEmpty` marker on the PM node. Use that explicit marker
  // (not a shape heuristic) to drop the filler on save — an authored
  // `<w:sdtContent><w:p/></w:sdtContent>` does NOT carry the marker
  // and its empty paragraph survives the round trip intact. If the
  // user typed into the filler we still preserve the paragraph,
  // matching their intent.
  const wasOriginallyEmpty = attrs._originallyEmpty === true;
  const content =
    wasOriginallyEmpty && isStillSyntheticFiller(extracted) ? [] : extracted;

  return { type: "blockSdt", properties, content };
}

function convertPMBlockCustomXml(
  node: PMNode,
  styleResolver: StyleEngine | null,
): BlockCustomXml {
  const { openingXml, closingXml, _originallyEmpty, insertion, deletion } =
    expectBlockCustomXmlAttrs(node);
  const innerDoc = node.type.schema.node("doc", null, node.content);
  const extracted = extractBlocks(innerDoc, "inherit", styleResolver);
  const content =
    _originallyEmpty === true && isStillSyntheticFiller(extracted)
      ? []
      : extracted;
  return {
    type: "blockCustomXml",
    openingXml,
    closingXml,
    content,
    ...(insertion === undefined || insertion === null ? {} : { insertion }),
    ...(deletion === undefined || deletion === null ? {} : { deletion }),
  };
}

function isStillSyntheticFiller(blocks: BlockContent[]): boolean {
  if (blocks.length !== 1) {
    return false;
  }
  const block = blocks[0];
  if (!block || block.type !== "paragraph") {
    return false;
  }
  if (block.content.length !== 0) {
    return false;
  }
  // Reject anything that signals real editing (formatting, mark changes,
  // section properties) — if the user authored content, preserve it.
  if (block.formatting !== undefined) {
    return false;
  }
  if (block.sectionProperties !== undefined) {
    return false;
  }
  if (block.propertyChanges !== undefined) {
    return false;
  }
  if (block.pPrMark !== undefined) {
    return false;
  }
  return true;
}

function appendTextBoxBlock(
  blocks: BlockContent[],
  node: PMNode,
  options: AppendTextBoxBlockOptions,
): PreviousStandaloneTextBox | null {
  const attrs = expectTextBoxAttrs(node);
  let paragraph = convertPMTextBox(node, options.styleResolver);
  const previousBlock = blocks.at(-1);
  if (
    attrs._docxPlacement === "inlineWithPrevious" &&
    previousBlock?.type === "paragraph"
  ) {
    appendPageBreaks(previousBlock, options.pendingPageBreaks);
    const anchorId = attrs._docxAnchorId;
    const anchorMarker = anchorId
      ? options.textBoxAnchorMarkers.get(anchorId)
      : undefined;
    const textBoxRun = findTextBoxShapeRun(paragraph.content);
    if (
      anchorId &&
      anchorMarker &&
      textBoxRun &&
      replaceTextBoxAnchorInBlocks(blocks, anchorMarker, textBoxRun)
    ) {
      options.textBoxAnchorMarkers.delete(anchorId);
      return null;
    }
    if (
      !mergeTextBoxIntoTrailingInlineSdts(
        previousBlock,
        paragraph,
        attrs._docxInlineSdts ?? [],
      )
    ) {
      previousBlock.content.push(...paragraph.content);
    }
    return null;
  }

  if (
    attrs._docxPlacement === "standalone" &&
    attrs._docxGroupId &&
    options.previousStandaloneTextBox?.groupId === attrs._docxGroupId
  ) {
    if (
      !mergeTextBoxIntoTrailingInlineSdts(
        options.previousStandaloneTextBox.paragraph,
        paragraph,
        attrs._docxInlineSdts ?? [],
      )
    ) {
      options.previousStandaloneTextBox.paragraph.content.push(
        ...paragraph.content,
      );
    }
    return options.previousStandaloneTextBox;
  }

  // This node stands in for the `w:p` it was lifted out of, so the host's
  // paragraph properties and attribute remainder go back on the paragraph
  // rebuilt for it.
  const host =
    attrs._docxPlacement === "standalone"
      ? textBoxHostParagraph(node)
      : undefined;
  if (host) {
    const hostParagraph = convertPMParagraph(
      host,
      undefined,
      undefined,
      options.styleResolver,
    );
    hostParagraph.content = paragraph.content;
    paragraph = hostParagraph;
  }
  if (
    attrs._docxPlacement === "standalone" &&
    attrs._preservedAttributes?.length
  ) {
    paragraph.preservedAttributes = attrs._preservedAttributes;
  }
  prependPageBreaks(paragraph, options.pendingPageBreaks);
  blocks.push(paragraph);
  return attrs._docxPlacement === "standalone" && attrs._docxGroupId
    ? { paragraph, groupId: attrs._docxGroupId }
    : null;
}

function mergeTextBoxIntoTrailingInlineSdts(
  target: Paragraph,
  incoming: Paragraph,
  inlineSdts: NonNullable<TextBoxAttrs["_docxInlineSdts"]>,
): boolean {
  if (inlineSdts.length === 0 || incoming.content.length !== 1) {
    return false;
  }
  const incomingSdt = incoming.content.at(0);
  const outerAttrs = inlineSdts.at(0);
  if (!outerAttrs || incomingSdt?.type !== "inlineSdt") {
    return false;
  }
  let targetSdt: InlineSdt | undefined;
  for (let index = target.content.length - 1; index >= 0; index -= 1) {
    const content = target.content[index];
    if (
      content?.type === "inlineSdt" &&
      sdtPropertiesMatchAttrs(content.properties, outerAttrs)
    ) {
      targetSdt = content;
      break;
    }
  }
  if (!targetSdt) {
    return false;
  }
  return mergeInlineSdtNodes(targetSdt, incomingSdt, inlineSdts, 0);
}

function mergeInlineSdtNodes(
  target: InlineSdt,
  incoming: InlineSdt,
  inlineSdts: NonNullable<TextBoxAttrs["_docxInlineSdts"]>,
  index: number,
): boolean {
  const attrs = inlineSdts[index];
  if (
    !attrs ||
    !sdtPropertiesMatchAttrs(target.properties, attrs) ||
    !sdtPropertiesMatchAttrs(incoming.properties, attrs)
  ) {
    return false;
  }
  if (index === inlineSdts.length - 1) {
    target.content.push(...incoming.content);
    return true;
  }
  const incomingNested = incoming.content.at(0);
  const nestedAttrs = inlineSdts[index + 1];
  if (!nestedAttrs || incomingNested?.type !== "inlineSdt") {
    return false;
  }
  let targetNested: InlineSdt | undefined;
  for (
    let nestedIndex = target.content.length - 1;
    nestedIndex >= 0;
    nestedIndex -= 1
  ) {
    const content = target.content[nestedIndex];
    if (
      content?.type === "inlineSdt" &&
      sdtPropertiesMatchAttrs(content.properties, nestedAttrs)
    ) {
      targetNested = content;
      break;
    }
  }
  if (!targetNested) {
    target.content.push(incomingNested);
    return true;
  }
  return mergeInlineSdtNodes(
    targetNested,
    incomingNested,
    inlineSdts,
    index + 1,
  );
}

function findTextBoxShapeRun(
  content: readonly ParagraphContent[],
): Run | undefined {
  for (const item of content) {
    if (item.type === "run") {
      if (
        item.content.some(
          (runContent) =>
            runContent.type === "shape" &&
            runContent.shape.shapeType === "textBox",
        )
      ) {
        return item;
      }
      continue;
    }
    if (
      item.type === "inlineSdt" ||
      item.type === "hyperlink" ||
      item.type === "inlineWrapper" ||
      item.type === "insertion" ||
      item.type === "deletion" ||
      item.type === "moveFrom" ||
      item.type === "moveTo"
    ) {
      const nestedContent =
        item.type === "hyperlink" ? item.children : item.content;
      const run = findTextBoxShapeRun(nestedContent);
      if (run) {
        return run;
      }
    }
  }
  return undefined;
}

function replaceTextBoxAnchorInBlocks(
  blocks: BlockContent[],
  marker: Run,
  textBoxRun: Run,
): boolean {
  for (const block of blocks) {
    if (block.type === "paragraph") {
      if (editTextBoxAnchorInContent(block.content, marker, textBoxRun)) {
        return true;
      }
      continue;
    }
    if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          if (replaceTextBoxAnchorInBlocks(cell.content, marker, textBoxRun)) {
            return true;
          }
        }
      }
      continue;
    }
    if (block.type !== "blockSdt" && block.type !== "blockCustomXml") {
      continue;
    }
    if (replaceTextBoxAnchorInBlocks(block.content, marker, textBoxRun)) {
      return true;
    }
  }
  return false;
}

/**
 * The inline list a text-box anchor run can be spliced out of, or nothing when
 * the item holds no such list.
 *
 * Only a complex field's displayed result is projected into the editor, so
 * its anchors belong to `fieldResult`; its instruction runs stay untouched.
 */
const textBoxAnchorHost = (
  item: ParagraphContent,
): ParagraphContent[] | undefined => {
  switch (item.type) {
    case "hyperlink":
      return item.children;
    case "simpleField":
      return item.content;
    case "complexField":
      return item.fieldResult;
    case "inlineSdt":
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
    case "inlineWrapper":
      return item.content;
    case "run":
    case "bookmarkStart":
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "commentReference":
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
    case "mathEquation":
    case "preservedInline":
      return undefined;
    default: {
      const unsupported: never = item;
      panic(`Unsupported paragraph content: ${JSON.stringify(unsupported)}`);
    }
  }
};

function editTextBoxAnchorInContent(
  content: ParagraphContent[],
  marker: Run,
  replacement?: Run,
): boolean {
  const anchorSlot = marker.content.at(0);
  if (!anchorSlot) return false;
  for (const [index, item] of content.entries()) {
    if (item.type === "run") {
      const slotIndex = item.content.indexOf(anchorSlot);
      if (slotIndex >= 0) {
        item.content.splice(slotIndex, 1, ...(replacement?.content ?? []));
        if (item.content.length === 0) content.splice(index, 1);
        return true;
      }
    }
    const nestedContent = textBoxAnchorHost(item);
    if (!nestedContent) {
      continue;
    }
    const hadContent = nestedContent.length > 0;
    if (editTextBoxAnchorInContent(nestedContent, marker, replacement)) {
      if (
        !replacement &&
        hadContent &&
        nestedContent.length === 0 &&
        item.type !== "simpleField" &&
        item.type !== "complexField"
      ) {
        content.splice(index, 1);
      }
      return true;
    }
  }
  return false;
}

function removeUnresolvedTextBoxAnchors(
  blocks: BlockContent[],
  markers: ReadonlyMap<string, Run>,
): void {
  for (const marker of markers.values()) {
    removeTextBoxAnchorFromBlocks(blocks, marker);
  }
}

function removeTextBoxAnchorFromBlocks(
  blocks: BlockContent[],
  marker: Run,
): boolean {
  for (const block of blocks) {
    if (block.type === "paragraph") {
      if (editTextBoxAnchorInContent(block.content, marker)) {
        return true;
      }
      continue;
    }
    if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          if (removeTextBoxAnchorFromBlocks(cell.content, marker)) {
            return true;
          }
        }
      }
      continue;
    }
    if (block.type !== "blockSdt" && block.type !== "blockCustomXml") {
      continue;
    }
    if (removeTextBoxAnchorFromBlocks(block.content, marker)) {
      return true;
    }
  }
  return false;
}

/**
 * Inverse of toProseDoc's listRendering → list* attrs flattening. Markdown
 * export (`toMarkdown`) and re-layout of the rebuilt Document key off
 * `paragraph.listRendering`; without this, every edited document loses its
 * list markers on the way out of the editor.
 */
function listRenderingFromAttrs(
  attrs: ParagraphAttrs,
): Paragraph["listRendering"] {
  const numId = paragraphNumberingReferenceId(
    effectiveParagraphNumbering(
      paragraphNumberingSourcesFromBoundary({
        numPr: attrs.numPr,
        numPrFromStyle: attrs.numPrFromStyle,
      }),
    ),
  );
  if (numId === undefined) {
    return undefined;
  }
  if (!hasListRendering(attrs)) {
    return undefined;
  }
  return listRenderingFieldsFromAttrs({ attrs, numId });
}

/**
 * Create a paragraph containing only a page break run (for DOCX serialization)
 */
function createPageBreakParagraph(): Paragraph {
  const breakContent: BreakContent = { type: "break", breakType: "page" };
  const run: Run = { type: "run", content: [breakContent] };
  return {
    type: "paragraph",
    content: [run],
  };
}

function createPageBreakRun(): Run {
  return {
    type: "run",
    content: [{ type: "break", breakType: "page" }],
  };
}

function prependPageBreaks(paragraph: Paragraph, count: number): void {
  for (let index = 0; index < count; index += 1) {
    paragraph.content.unshift(createPageBreakRun());
  }
}

function appendPageBreaks(paragraph: Paragraph, count: number): void {
  for (let index = 0; index < count; index += 1) {
    paragraph.content.push(createPageBreakRun());
  }
}

/**
 * Convert a ProseMirror paragraph node to our Paragraph type
 */
function convertPMParagraph(
  node: PMNode,
  documentCounts?: TrackedChangeCounts,
  textBoxAnchorMarkers?: Map<string, Run>,
  styleResolver: StyleEngine | null = null,
): Paragraph {
  const attrs = expectParagraphAttrs(node);
  const paragraphStyleContext = savedParagraphRunStyleContext(
    node,
    styleResolver,
  );
  let content = extractParagraphContent(
    node,
    documentCounts,
    attrs._emptyHyperlinks ?? undefined,
    textBoxAnchorMarkers,
    attrs.renderedPageBreakBefore === true,
    {
      baseParagraphFormatting: paragraphStyleContext.baseParagraphFormatting,
      inheritedFormatting: paragraphStyleContext.paragraphFormatting,
      styleResolver,
    },
  );

  // Emit BookmarkStart/End from bookmarks attr (for TOC anchors, cross-references)
  const bookmarks = attrs.bookmarks as
    { id: number; name: string }[] | undefined;
  if (bookmarks && bookmarks.length > 0) {
    const starts: ParagraphContent[] = bookmarks.map((b) => ({
      type: "bookmarkStart" as const,
      id: b.id,
      name: b.name,
    }));
    const ends: ParagraphContent[] = bookmarks.map((b) => ({
      type: "bookmarkEnd" as const,
      id: b.id,
    }));
    content = [...starts, ...content, ...ends];
  }

  const paragraph: Paragraph = {
    type: "paragraph",
    content,
  };
  if (attrs.paraId) {
    paragraph.paraId = canonicalHexId(attrs.paraId);
  }
  if (attrs.textId) {
    paragraph.textId = canonicalHexId(attrs.textId);
  }
  if (attrs.reviewCarrier) {
    paragraph.reviewCarrier = attrs.reviewCarrier;
  }
  const pFormatting = paragraphAttrsToFormatting(attrs);
  if (pFormatting) {
    paragraph.formatting = pFormatting;
  }
  const inheritedIndentation =
    effectiveParagraphNumbering(
      paragraphNumberingSourcesFromBoundary({
        numPr: attrs.numPr,
        numPrFromStyle: attrs.numPrFromStyle,
      }),
    )?.kind === "reference"
      ? paragraphIndentationFromFormatting(attrs._resolvedFormatting)
      : undefined;
  if (inheritedIndentation) {
    assignParagraphIndentationProjection({
      paragraph,
      authored: pFormatting,
      inherited: inheritedIndentation,
    });
  } else {
    // The attrs give the properties the paragraph states, and no list level
    // projects onto them: a baseline its source paragraph was read with
    // does not reinterpret them.
    registerStatedParagraphFormatting(paragraph);
  }
  const listRendering = listRenderingFromAttrs(attrs);
  if (listRendering) {
    paragraph.listRendering = listRendering;
  }
  // A folded list-number field is hidden only while this paragraph's marker
  // shows it; every other one goes back on the line before it is written.
  normalizeFoldedListNumbers(paragraph);
  if (attrs._instructionContinues) {
    paragraph.instructionContinues = true;
  }
  if (attrs.renderedPageBreakBefore) {
    paragraph.renderedPageBreakBefore = true;
  }

  // The section record, by reference: `keepTheSectionBreakOnTheLastParagraphThatCarriesIt`
  // below is what decides which paragraph holding this object ends the section.
  if (attrs._sectionProperties) {
    paragraph.sectionProperties = attrs._sectionProperties;
  }

  // Restore `w:pPrChange` entries that PM carried opaquely. The editor
  // doesn't surface them in UI, but they must survive an edit so the
  // saved DOCX still contains the property-change history Word relies
  // on. Shallow-clone the array so the rebuilt Folio document doesn't
  // share a mutable reference with PM's attrs.
  if (attrs._propertyChanges && attrs._propertyChanges.length > 0) {
    paragraph.propertyChanges = attrs._propertyChanges.map(
      propertyChangeFromAttrs,
    );
  }

  if (attrs.pPrMark) {
    paragraph.pPrMark = paragraphMarkFromAttrs(attrs.pPrMark);
  }
  if (attrs._markPropertyChange !== undefined) {
    const change = attrs._markPropertyChange;
    paragraph.markPropertyChange = {
      ...change,
      info: withoutReviewProvenance(change.info),
      ...(change.previousMarkRecords === undefined
        ? {}
        : {
            previousMarkRecords: change.previousMarkRecords.map(
              ({ kind, info }) => ({
                kind,
                info: withoutReviewProvenance(info),
              }),
            ),
          }),
    };
  }

  // The attribute remainder, by reference: `keepOneRecordCarriedByIdentity`
  // below is what decides whether this paragraph is the one that authored it.
  if (attrs._preservedAttributes && attrs._preservedAttributes.length > 0) {
    paragraph.preservedAttributes = attrs._preservedAttributes;
  }

  const finalizedFormatting = finalizeParagraphFormatting(paragraph.formatting);
  if (finalizedFormatting === undefined) {
    delete paragraph.formatting;
  } else {
    paragraph.formatting = finalizedFormatting;
  }
  linkParagraphPropertySourceCandidate(paragraph, node);
  return paragraph;
}

/** A revision's info without the review surface's suggestion provenance. */
const withoutReviewProvenance = <Info extends object>(info: Info): Info => {
  const serialized = { ...info };
  Reflect.deleteProperty(serialized, "provenance");
  Reflect.deleteProperty(serialized, "suggestionId");
  return serialized;
};

/**
 * A paragraph mark as the model holds it. Suggested records were stripped
 * before this point; an accepted one's provenance stays on the review surface.
 */
const paragraphMarkFromAttrs = (
  mark: ParagraphMarkChange,
): ParagraphMarkChange => ({
  ...mark,
  info: withoutReviewProvenance(mark.info),
  ...(mark.deletion === undefined
    ? {}
    : {
        deletion: {
          ...mark.deletion,
          info: withoutReviewProvenance(mark.deletion.info),
        },
      }),
});

const propertyChangeFromAttrs = (
  change: ParagraphPropertyChangeAttrs,
): ParagraphPropertyChange => {
  const { previousFormatting, currentFormatting, info, ...changeInfo } = change;
  const serializedInfo = { ...info };
  Reflect.deleteProperty(serializedInfo, "provenance");
  Reflect.deleteProperty(serializedInfo, "suggestionId");
  const normalizedChangeInfo = { ...changeInfo, info: serializedInfo };
  if (previousFormatting === undefined) {
    return currentFormatting === undefined
      ? normalizedChangeInfo
      : { ...normalizedChangeInfo, currentFormatting };
  }
  // Attr null encodes an absent source slot; style inheritance remains separate.
  const { numPr, numPrFromStyle, ...previousWithoutNumPr } = previousFormatting;
  const normalizedPrevious =
    numPr == null ? previousWithoutNumPr : { ...previousWithoutNumPr, numPr };
  // Clearing a rendered list is editor bookkeeping, not a DOCX formatting property.
  for (const key of LIST_RENDERING_ATTR_KEYS) {
    if (normalizedPrevious[key] == null)
      Reflect.deleteProperty(normalizedPrevious, key);
  }
  // A recorded marker is its level's template, as the record reads back from
  // a saved file: the number the counters gave it belongs to where the
  // paragraph stood when the record was written.
  if (normalizedPrevious.listMarkerTemplate != null)
    normalizedPrevious.listMarker = normalizedPrevious.listMarkerTemplate;
  return {
    ...normalizedChangeInfo,
    previousFormatting: {
      ...normalizedPrevious,
      ...(numPrFromStyle == null ? {} : { numPrFromStyle }),
    },
    ...(currentFormatting !== undefined && { currentFormatting }),
  };
};

/**
 * What the paragraph states itself for one `w:pPr` field, as opposed to what
 * the style cascade resolved into the same attr.
 *
 * `undefined` means the paragraph states nothing and the field must stay
 * absent: a materialised value is a direct override that outranks the style it
 * was read from, and a later edit to that style no longer reaches the
 * paragraph. A value the source stated directly is always authored, even when
 * it happens to equal the style's.
 */
const authoredParagraphValue = <Field extends keyof ParagraphFormatting>(
  field: Field,
  value: DeepReadonly<ParagraphFormatting[Field]> | undefined,
  orig: DeepReadonly<ParagraphFormatting> | undefined,
  resolved: DeepReadonly<ParagraphFormatting> | undefined,
): DeepReadonly<ParagraphFormatting[Field]> | undefined => {
  if (value === undefined) {
    return undefined;
  }
  if (orig?.[field] !== undefined) {
    return value;
  }
  return sameResolvedValue(value, resolved?.[field]) ? undefined : value;
};

/**
 * OOXML boolean paragraph toggles are tri-state: `true` (on), `false` (explicit
 * off, serialized as `w:val="0"`), and `null`/`undefined` (inherit). A
 * truthiness check (`if (attrs.key)`) silently collapses explicit `false` into
 * "inherit", dropping the user's decision on save. Branch on `== null` so every
 * toggle routed through here preserves `false`. (Direction is handled
 * separately via the `direction` discriminated union, not this helper.)
 */
type BooleanToggleKey = Extract<
  StyleResolvedParagraphField,
  | "pageBreakBefore"
  | "widowControl"
  | "keepNext"
  | "keepLines"
  | "runInWithNext"
  | "snapToGrid"
  | "kinsoku"
  | "autoSpaceDE"
  | "autoSpaceDN"
  | "overflowPunctuation"
  | "suppressAutoHyphens"
>;

function assignBooleanToggle(
  result: ParagraphFormatting,
  attrs: ParagraphAttrs,
  orig: ParagraphFormatting,
  key: BooleanToggleKey,
): void {
  // Tri-state: `true`/`false` are explicit decisions to keep; `null`/`undefined`
  // is "undecided" and clears the toggle. `exactOptionalPropertyTypes` forbids
  // assigning `undefined`, and `no-dynamic-delete` forbids `delete result[key]`,
  // so the undecided branch clears via `Reflect.deleteProperty`. This preserves
  // an explicit `false` that a truthiness check would have dropped.
  const value = authoredParagraphValue(
    key,
    attrs[key] ?? undefined,
    orig,
    attrs._resolvedFormatting,
  );
  if (value === (orig[key] ?? undefined)) {
    return;
  }
  if (value === undefined) {
    Reflect.deleteProperty(result, key);
  } else {
    result[key] = value;
  }
}

const PARAGRAPH_INDENTATION_VALUE_FIELDS = [
  "indentLeft",
  "indentRight",
  "indentFirstLine",
] as const;

/**
 * `w:ind` as the paragraph states it now.
 *
 * An indentation command edits the attrs and leaves `_originalFormatting`
 * alone, so a paragraph that arrived with any `w:pPr` of its own saved its
 * source indentation whatever the editor showed. A field the source stated is
 * written at its current value; one it did not is written only when the style
 * cascade does not already supply that value, as for a paragraph without
 * `_originalFormatting`.
 */
function assignParagraphIndentation(
  result: ParagraphFormatting,
  attrs: ParagraphAttrs,
  orig: ParagraphFormatting,
): void {
  let changed = false;
  for (const key of PARAGRAPH_INDENTATION_VALUE_FIELDS) {
    const value = authoredParagraphValue(
      key,
      attrs[key] ?? undefined,
      orig,
      attrs._resolvedFormatting,
    );
    if (value === (orig[key] ?? undefined)) {
      continue;
    }
    changed = true;
    if (value === undefined) {
      Reflect.deleteProperty(result, key);
    } else {
      result[key] = value;
    }
  }
  // `hangingIndent` reads as the sign of `indentFirstLine` and means nothing
  // without it.
  const hanging =
    result.indentFirstLine !== undefined && attrs.hangingIndent === true;
  // A false hanging flag is redundant beside a first-line value, and parsing
  // the resulting w:firstLine does not recreate it.
  if (
    !changed &&
    hanging === (orig.hangingIndent === true) &&
    !(result.indentFirstLine !== undefined && orig.hangingIndent === false)
  ) {
    return;
  }
  if (hanging) {
    result.hangingIndent = true;
  } else {
    Reflect.deleteProperty(result, "hangingIndent");
  }
}

function paragraphAttrsToFormatting(
  attrs: ParagraphAttrs,
): ParagraphFormatting | undefined {
  const directAlignment = directParagraphAlignment(attrs);
  const directSpacing = directParagraphSpacing(attrs);
  // If we have the original inline formatting from the DOCX, use it as a base
  // for lossless round-trip. This preserves properties like contextualSpacing,
  // widowControl, beforeAutospacing, runProperties, etc. that aren't tracked
  // as individual PM attrs. It also avoids "inlining" style-inherited values
  // (spacing, indentation, numPr) which would override style definitions
  // and break rendering in Word/Pages/Google Docs.
  //
  // We then apply overrides for any properties the user may have changed
  // via editor commands (alignment, list toggle, etc.).
  const spaceBefore = Reflect.get(attrs, "spaceBefore");
  const spaceAfter = Reflect.get(attrs, "spaceAfter");
  const beforeHasAutospacingBase = hasAutospacingBaseSide(
    attrs._autospacingBase,
    "before",
  );
  const afterHasAutospacingBase = hasAutospacingBaseSide(
    attrs._autospacingBase,
    "after",
  );
  const beforeOriginalAutospacing =
    attrs._originalFormatting?.beforeAutospacing === true;
  const afterOriginalAutospacing =
    attrs._originalFormatting?.afterAutospacing === true;
  const beforeAutospacingEdited = beforeHasAutospacingBase
    ? !autospacingMatchesBase(attrs._autospacingBase, "before", spaceBefore)
    : beforeOriginalAutospacing && attrs._autospacingBase == null;
  const afterAutospacingEdited = afterHasAutospacingBase
    ? !autospacingMatchesBase(attrs._autospacingBase, "after", spaceAfter)
    : afterOriginalAutospacing && attrs._autospacingBase == null;
  const beforeIsInherited =
    attrs.spacingFromDocDefaults?.before === true ||
    attrs.spacingFromImplicitDefaultStyle?.before === true;
  const afterIsInherited =
    attrs.spacingFromDocDefaults?.after === true ||
    attrs.spacingFromImplicitDefaultStyle?.after === true;
  const shouldSerializeSpaceBefore =
    typeof spaceBefore === "number" &&
    (attrs.spacingExplicit?.before === true ||
      beforeAutospacingEdited ||
      (!beforeIsInherited && !beforeHasAutospacingBase));
  const shouldSerializeSpaceAfter =
    typeof spaceAfter === "number" &&
    (attrs.spacingExplicit?.after === true ||
      afterAutospacingEdited ||
      (!afterIsInherited && !afterHasAutospacingBase));
  const hasDirectLineSpacing = directSpacing?.lineSpacing !== undefined;
  const hasDirectLineSpacingRule = directSpacing?.lineSpacingRule !== undefined;

  if (attrs._originalFormatting) {
    const orig = attrs._originalFormatting;
    const result = { ...orig };

    if (beforeAutospacingEdited) {
      result.beforeAutospacing = false;
      if (typeof spaceBefore === "number") {
        result.spaceBefore = spaceBefore;
      } else {
        delete result.spaceBefore;
      }
    }
    if (afterAutospacingEdited) {
      result.afterAutospacing = false;
      if (typeof spaceAfter === "number") {
        result.spaceAfter = spaceAfter;
      } else {
        delete result.spaceAfter;
      }
    }

    // A spacing command is a direct override even when the imported value was
    // inherited from a style. Keep the explicit zero instead of dropping the
    // side and letting the style value reappear on the next load.
    if (orig.spaceBefore !== undefined || attrs.spacingExplicit?.before) {
      if (typeof spaceBefore === "number") {
        result.spaceBefore = spaceBefore;
      } else {
        Reflect.deleteProperty(result, "spaceBefore");
      }
    }
    if (orig.spaceAfter !== undefined || attrs.spacingExplicit?.after) {
      if (typeof spaceAfter === "number") {
        result.spaceAfter = spaceAfter;
      } else {
        Reflect.deleteProperty(result, "spaceAfter");
      }
    }

    const originalHasDirectLineSpacing = orig.lineSpacing !== undefined;
    if (hasDirectLineSpacing || originalHasDirectLineSpacing) {
      if (typeof attrs.lineSpacing === "number") {
        result.lineSpacing = attrs.lineSpacing;
      } else {
        Reflect.deleteProperty(result, "lineSpacing");
      }
    }
    const originalHasDirectLineSpacingRule = orig.lineSpacingRule !== undefined;
    if (hasDirectLineSpacingRule || originalHasDirectLineSpacingRule) {
      if (attrs.lineSpacingRule) {
        result.lineSpacingRule = attrs.lineSpacingRule;
      } else {
        Reflect.deleteProperty(result, "lineSpacingRule");
      }
    }

    // The effective value stays available for layout, but only the separately
    // tracked direct value belongs in `w:pPr/w:jc`.
    if (directAlignment === undefined) {
      Reflect.deleteProperty(result, "alignment");
    } else {
      result.alignment = directAlignment;
    }
    const statedNumbering = attrs.numPr;
    if (
      isStyleSourcedParagraphNumbering(statedNumbering, attrs.numPrFromStyle)
    ) {
      // The numbering still comes verbatim from the paragraph style — don't
      // materialize it as direct formatting (see ParagraphAttrs.numPrFromStyle).
      delete result.numPr;
      delete result.numPrFromStyle;
    } else if (!sameStatedParagraphNumbering(statedNumbering, orig.numPr)) {
      if (statedNumbering !== undefined) {
        result.numPr = statedNumbering;
      } else {
        delete result.numPr;
      }
      delete result.numPrFromStyle;
    } else if (
      !sameStatedParagraphNumbering(
        attrs.numPrFromStyle ?? undefined,
        orig.numPrFromStyle,
      )
    ) {
      // The inherited tier is the current style's: a restyle replaced or
      // removed the numbering the paragraph was read with.
      if (attrs.numPrFromStyle == null) {
        delete result.numPrFromStyle;
      } else {
        result.numPrFromStyle = attrs.numPrFromStyle;
      }
    }
    if (attrs.styleId !== (orig.styleId ?? undefined)) {
      if (attrs.styleId) {
        result.styleId = attrs.styleId;
      } else {
        delete result.styleId;
      }
    }
    assignParagraphIndentation(result, attrs, orig);
    assignBooleanToggle(result, attrs, orig, "pageBreakBefore");
    assignBooleanToggle(result, attrs, orig, "widowControl");
    assignBooleanToggle(result, attrs, orig, "keepNext");
    assignBooleanToggle(result, attrs, orig, "keepLines");
    assignBooleanToggle(result, attrs, orig, "runInWithNext");
    assignBooleanToggle(result, attrs, orig, "snapToGrid");
    assignBooleanToggle(result, attrs, orig, "kinsoku");
    assignBooleanToggle(result, attrs, orig, "autoSpaceDE");
    assignBooleanToggle(result, attrs, orig, "autoSpaceDN");
    assignBooleanToggle(result, attrs, orig, "overflowPunctuation");
    assignBooleanToggle(result, attrs, orig, "suppressAutoHyphens");
    if (attrs.spacingExplicit !== orig.spacingExplicit) {
      if (attrs.spacingExplicit) {
        result.spacingExplicit = writableCopy<
          NonNullable<ParagraphFormatting["spacingExplicit"]>
        >(attrs.spacingExplicit);
      } else {
        delete result.spacingExplicit;
      }
    }
    // Resolve the paragraph direction to the OOXML `w:bidi` tri-state. An
    // explicit `false` (forced LTR) is preserved so it serializes as
    // `<w:bidi w:val="0"/>` and survives save/reload; `undefined` (undecided,
    // or merely auto-detected — see `directionToAuthoredBidi`) clears it. A
    // direction that only echoes the style's `w:bidi` is not the paragraph's
    // own decision and must not become direct formatting.
    const bidi = authoredParagraphValue(
      "bidi",
      directionToAuthoredBidi(attrs.direction),
      orig,
      attrs._resolvedFormatting,
    );
    if (bidi !== (orig.bidi ?? undefined)) {
      if (bidi === undefined) {
        delete result.bidi;
      } else {
        result.bidi = bidi;
      }
    }

    return finalizeParagraphFormatting(result);
  }

  // Fallback: reconstruct formatting from individual attrs (e.g. for
  // newly created paragraphs that don't have _originalFormatting). Every
  // `style-resolved-attr` field is read through `authored`, so a value the
  // paragraph only inherits stays out of the direct `w:pPr`.
  const resolved = attrs._resolvedFormatting;
  const authored = <Field extends StyleResolvedParagraphField>(
    field: Field,
    value: DeepReadonly<ParagraphFormatting[Field]> | null | undefined,
  ): DeepReadonly<ParagraphFormatting[Field]> | undefined =>
    authoredParagraphValue(field, value ?? undefined, undefined, resolved);

  const outlineLevel = authored(
    "outlineLevel",
    Reflect.get(attrs, "outlineLevel"),
  );
  const bidi = authored("bidi", directionToAuthoredBidi(attrs.direction));
  const snapToGrid = authored("snapToGrid", attrs.snapToGrid);
  // A zero left or first-line indent is stated only where a numbering level
  // could supply another value; elsewhere it reads as the absent default.
  const numbered =
    paragraphNumberingReferenceId(
      effectiveParagraphNumbering(
        paragraphNumberingSourcesFromBoundary({
          numPr: attrs.numPr,
          numPrFromStyle: attrs.numPrFromStyle,
        }),
      ),
    ) !== undefined;
  const statedIndent = (value: number | undefined): number | undefined =>
    value === 0 && !numbered ? undefined : value;
  const indentLeft = statedIndent(authored("indentLeft", attrs.indentLeft));
  const indentRight = authored("indentRight", attrs.indentRight);
  const indentFirstLine = statedIndent(
    authored("indentFirstLine", attrs.indentFirstLine),
  );
  const borders = authored("borders", attrs.borders);
  const shading = authored("shading", attrs.shading);
  const tabs = authored("tabs", attrs.tabs);
  const contextualSpacing = authored(
    "contextualSpacing",
    attrs.contextualSpacing,
  );
  const pageBreakBefore = authored("pageBreakBefore", attrs.pageBreakBefore);
  const widowControl = authored("widowControl", attrs.widowControl);
  const keepNext = authored("keepNext", attrs.keepNext);
  const keepLines = authored("keepLines", attrs.keepLines);
  const runInWithNext = authored("runInWithNext", attrs.runInWithNext);
  const kinsoku = authored("kinsoku", attrs.kinsoku);
  const autoSpaceDE = authored("autoSpaceDE", attrs.autoSpaceDE);
  const autoSpaceDN = authored("autoSpaceDN", attrs.autoSpaceDN);
  const overflowPunctuation = authored(
    "overflowPunctuation",
    attrs.overflowPunctuation,
  );
  const suppressAutoHyphens = authored(
    "suppressAutoHyphens",
    attrs.suppressAutoHyphens,
  );

  const hasDirectAlignment = directAlignment !== undefined;
  const hasFormatting =
    hasDirectAlignment ||
    shouldSerializeSpaceBefore ||
    shouldSerializeSpaceAfter ||
    beforeAutospacingEdited ||
    afterAutospacingEdited ||
    hasDirectLineSpacing ||
    hasDirectLineSpacingRule ||
    snapToGrid != null ||
    indentLeft !== undefined ||
    indentRight ||
    indentFirstLine !== undefined ||
    attrs.numPr ||
    attrs.styleId ||
    borders ||
    shading ||
    tabs ||
    outlineLevel !== undefined ||
    contextualSpacing ||
    attrs.spacingExplicit ||
    // Tri-state toggles: an explicit `false` is meaningful formatting and must
    // keep the paragraph from short-circuiting to "no formatting".
    bidi != null ||
    pageBreakBefore != null ||
    widowControl != null ||
    keepNext != null ||
    keepLines != null ||
    runInWithNext != null ||
    kinsoku != null ||
    autoSpaceDE != null ||
    autoSpaceDN != null ||
    overflowPunctuation != null ||
    suppressAutoHyphens != null;

  if (!hasFormatting) {
    return undefined;
  }

  const f: ParagraphFormatting = {};
  if (directAlignment !== undefined) {
    f.alignment = directAlignment;
  }
  if (shouldSerializeSpaceBefore) {
    f.spaceBefore = spaceBefore;
  }
  if (beforeAutospacingEdited) {
    f.beforeAutospacing = false;
  }
  if (shouldSerializeSpaceAfter) {
    f.spaceAfter = spaceAfter;
  }
  if (afterAutospacingEdited) {
    f.afterAutospacing = false;
  }
  if (hasDirectLineSpacing && typeof attrs.lineSpacing === "number") {
    f.lineSpacing = attrs.lineSpacing;
  }
  if (hasDirectLineSpacingRule && attrs.lineSpacingRule) {
    f.lineSpacingRule = attrs.lineSpacingRule;
  }
  if (snapToGrid != null) {
    f.snapToGrid = snapToGrid;
  }
  if (attrs.spacingExplicit) {
    f.spacingExplicit = writableCopy<
      NonNullable<ParagraphFormatting["spacingExplicit"]>
    >(attrs.spacingExplicit);
  }
  if (indentLeft !== undefined) {
    f.indentLeft = indentLeft;
  }
  if (indentRight) {
    f.indentRight = indentRight;
  }
  if (indentFirstLine !== undefined) {
    f.indentFirstLine = indentFirstLine;
  }
  if (attrs.hangingIndent && indentFirstLine) {
    f.hangingIndent = attrs.hangingIndent;
  }
  if (
    attrs.numPr !== undefined &&
    !isStyleSourcedParagraphNumbering(attrs.numPr, attrs.numPrFromStyle)
  ) {
    f.numPr = attrs.numPr;
  }
  if (attrs.styleId) {
    f.styleId = attrs.styleId;
  }
  // The saved document owns its formatting: these come from the paragraph's
  // attrs, which the editor state and the style cascade share.
  if (borders) {
    f.borders =
      writableCopy<NonNullable<ParagraphFormatting["borders"]>>(borders);
  }
  if (shading) {
    f.shading =
      writableCopy<NonNullable<ParagraphFormatting["shading"]>>(shading);
  }
  if (tabs) {
    f.tabs = writableCopy<NonNullable<ParagraphFormatting["tabs"]>>(tabs);
  }
  if (outlineLevel !== undefined) {
    f.outlineLevel = outlineLevel;
  }
  if (contextualSpacing) {
    f.contextualSpacing = contextualSpacing;
  }
  // Preserve explicit tri-state decisions, including `false` (which serializes
  // as `w:val="0"`); only undecided `null` is omitted.
  if (bidi != null) {
    f.bidi = bidi;
  }
  if (pageBreakBefore != null) {
    f.pageBreakBefore = pageBreakBefore;
  }
  if (widowControl != null) {
    f.widowControl = widowControl;
  }
  if (keepNext != null) {
    f.keepNext = keepNext;
  }
  if (keepLines != null) {
    f.keepLines = keepLines;
  }
  if (runInWithNext != null) {
    f.runInWithNext = runInWithNext;
  }
  if (kinsoku != null) {
    f.kinsoku = kinsoku;
  }
  if (autoSpaceDE != null) {
    f.autoSpaceDE = autoSpaceDE;
  }
  if (autoSpaceDN != null) {
    f.autoSpaceDN = autoSpaceDN;
  }
  if (overflowPunctuation != null) {
    f.overflowPunctuation = overflowPunctuation;
  }
  if (suppressAutoHyphens != null) {
    f.suppressAutoHyphens = suppressAutoHyphens;
  }
  return finalizeParagraphFormatting(f);
}

/**
 * Extract paragraph content (runs, hyperlinks) from ProseMirror paragraph
 *
 * Coalesces consecutive text with the same marks into single Runs
 * for efficient DOCX representation.
 */
type TrackedRunWrapper = Extract<
  ParagraphContent,
  { type: "insertion" | "deletion" | "moveFrom" | "moveTo" }
>;

type CreateTrackedRunWrapperOptions = {
  type: TrackedRunWrapper["type"];
  info: TrackedChangeInfo;
  child?: TrackedRunWrapper["content"][number];
  resolutionJoins?: TrackedRunWrapper["resolutionJoins"];
};

function createTrackedRunWrapper({
  type,
  info,
  child,
  resolutionJoins,
}: CreateTrackedRunWrapperOptions): TrackedRunWrapper {
  const content = child ? [child] : [];
  const provenance =
    resolutionJoins === undefined
      ? {}
      : { resolutionJoins: structuredClone(resolutionJoins) };
  if (type === "insertion") {
    return { type, info, content, ...provenance };
  }
  if (type === "deletion") {
    return { type, info, content, ...provenance };
  }
  if (type === "moveFrom") {
    return { type, info, content, ...provenance };
  }
  return { type, info, content, ...provenance };
}

type RunFormattingContext = {
  baseParagraphFormatting: DeepReadonly<TextFormatting> | undefined;
  inheritedFormatting: DeepReadonly<TextFormatting> | undefined;
  styleResolver: RunStyleResolver | null;
};

/**
 * Comment ids in the order their markers are written at a shared boundary.
 *
 * Two ranges that begin or end at the same position have no order in the
 * editor, where each is a mark, so every emission site orders them by id: a
 * boundary written in the order the marks happened to open is a different
 * document each time the same one is saved.
 */
const byCommentId = (ids: Iterable<number>): number[] =>
  [...ids].toSorted((a, b) => a - b);

type InlineWrapperHyperlinkOrigin = {
  hyperlinkIndex: number;
  stackStart: number;
};

/** The authored hyperlink that owns a suffix of the node's wrapper stack. */
const inlineWrapperHyperlinkOriginOf = (
  node: PMNode,
): InlineWrapperHyperlinkOrigin | undefined => {
  const mark = node.marks.find(
    (candidate) => candidate.type.name === INLINE_WRAPPER_MARK_NAME,
  );
  if (!mark) {
    return undefined;
  }
  const attrs = expectInlineWrapperMarkAttrs(mark);
  if (
    typeof attrs._docxHyperlinkIndex !== "number" ||
    typeof attrs._docxInsideHyperlinkStackStart !== "number"
  ) {
    return undefined;
  }
  return {
    hyperlinkIndex: attrs._docxHyperlinkIndex,
    stackStart: attrs._docxInsideHyperlinkStackStart,
  };
};

/** Where one run of inline items carrying the same wrapper stack begins. */
type InlineWrapperGroup = {
  /** An index into the emitted content, not into the editor's inline sequence. */
  start: number;
  stack: readonly InlineWrapperLayer[];
  origin?: InlineWrapperHyperlinkOrigin;
};

const isRevisionWrapper = (item: ParagraphContent): item is TrackedRunWrapper =>
  item.type === "insertion" ||
  item.type === "deletion" ||
  item.type === "moveFrom" ||
  item.type === "moveTo";

/** `stack` closed around `content`, outermost layer first. */
const nestInlineWrappers = (
  stack: readonly InlineWrapperLayer[],
  content: ParagraphContent[],
): InlineWrapper => {
  const innermost = stack.at(-1);
  if (innermost === undefined) {
    panic("An inline wrapper group carries no layer");
  }
  let wrapper = inlineWrapperMember(innermost, content);
  for (const layer of stack.slice(0, -1).toReversed()) {
    wrapper = inlineWrapperMember(layer, [wrapper]);
  }
  return wrapper;
};

/**
 * The emitted sequence with each wrapper group nested back into the wrappers
 * `toProseDoc` lifted off it.
 *
 * A revision may be inside some wrapper layers and outside others. Its mark
 * records how many layers preceded it in the source, since a ProseMirror mark
 * set cannot express that order. Adjacent items with the same outer layers
 * share one wrapper rather than splitting it around each revision.
 *
 * A group with nothing in it writes no wrapper: an authored wrapper whose
 * content was deleted or rejected is gone, and an empty one says nothing.
 */
const nestInsideHyperlink = (
  item: ParagraphContent,
  stack: readonly InlineWrapperLayer[],
  hyperlinkIndex: number,
  indices: WeakMap<Hyperlink, number>,
): boolean => {
  if (item.type === "hyperlink") {
    if (indices.get(item) !== hyperlinkIndex) {
      return false;
    }
    item.children = [nestInlineWrappers(stack, item.children)];
    return true;
  }
  if (isRevisionWrapper(item)) {
    let nested = false;
    for (const child of item.content) {
      if (nestInsideHyperlink(child, stack, hyperlinkIndex, indices)) {
        nested = true;
      }
    }
    return nested;
  }
  return false;
};

const nestRevisionAwareInlineWrappers = (
  items: readonly ParagraphContent[],
  stack: readonly InlineWrapperLayer[],
  revisionOuterWrapperCounts: WeakMap<TrackedRunWrapper, number>,
  layerIndex = 0,
): ParagraphContent[] => {
  if (layerIndex === stack.length) {
    return [...items];
  }
  const nested: ParagraphContent[] = [];
  let pending: ParagraphContent[] = [];
  const closeLayer = (): void => {
    if (pending.length === 0) {
      return;
    }
    const layer = stack[layerIndex];
    if (layer === undefined) {
      panic("An inline wrapper layer disappeared during reconstruction");
    }
    nested.push(
      inlineWrapperMember(
        layer,
        nestRevisionAwareInlineWrappers(
          pending,
          stack,
          revisionOuterWrapperCounts,
          layerIndex + 1,
        ),
      ),
    );
    pending = [];
  };
  for (const item of items) {
    if (
      !isRevisionWrapper(item) ||
      (revisionOuterWrapperCounts.get(item) ?? 0) > layerIndex
    ) {
      pending.push(item);
      continue;
    }
    closeLayer();
    item.content = [nestInlineWrappers(stack.slice(layerIndex), item.content)];
    nested.push(item);
  }
  closeLayer();
  return nested;
};

const sameRevisionLayer = (
  left: TrackedRevisionAncestor,
  right: TrackedRevisionAncestor,
): boolean =>
  left.type === right.type &&
  left.revisionId === right.revisionId &&
  left.author === right.author &&
  left.date === right.date &&
  left.utcDate === right.utcDate &&
  left.initials === right.initials &&
  left.outerWrapperCount === right.outerWrapperCount &&
  JSON.stringify(left.resolutionJoins) ===
    JSON.stringify(right.resolutionJoins);

const revisionInfoFromLayer = (
  layer: TrackedRevisionAncestor,
): TrackedChangeInfo => ({
  id: layer.revisionId,
  author: layer.author,
  ...(layer.date ? { date: layer.date } : {}),
  ...(layer.utcDate
    ? { utcDate: { attribute: DATE_UTC_ATTRIBUTE, value: layer.utcDate } }
    : {}),
  ...(layer.initials ? { initials: layer.initials } : {}),
});

const nestRevisionAncestors = (
  items: readonly ParagraphContent[],
  ancestorsByWrapper: WeakMap<
    TrackedRunWrapper,
    readonly TrackedRevisionAncestor[]
  >,
  revisionOuterWrapperCounts: WeakMap<TrackedRunWrapper, number>,
): ParagraphContent[] => {
  const nested: ParagraphContent[] = [];
  const open: { layer: TrackedRevisionAncestor; wrapper: TrackedRunWrapper }[] =
    [];
  for (const item of items) {
    if (!isRevisionWrapper(item)) {
      open.length = 0;
      nested.push(item);
      continue;
    }
    const ownLayer: TrackedRevisionAncestor = {
      type: item.type,
      revisionId: item.info.id,
      author: item.info.author,
      ...(item.info.date ? { date: item.info.date } : {}),
      ...(item.info.utcDate ? { utcDate: item.info.utcDate.value } : {}),
      ...(item.info.initials ? { initials: item.info.initials } : {}),
      outerWrapperCount: revisionOuterWrapperCounts.get(item) ?? 0,
      ...(item.resolutionJoins === undefined
        ? {}
        : { resolutionJoins: item.resolutionJoins }),
    };
    const path = [...(ancestorsByWrapper.get(item) ?? []), ownLayer];
    let shared = 0;
    while (
      shared < open.length &&
      path[shared] &&
      sameRevisionLayer(open[shared]!.layer, path[shared]!)
    ) {
      shared += 1;
    }
    open.length = shared;
    for (const layer of path.slice(shared)) {
      const wrapper = createTrackedRunWrapper({
        type: layer.type,
        info: revisionInfoFromLayer(layer),
        resolutionJoins: layer.resolutionJoins,
      });
      revisionOuterWrapperCounts.set(wrapper, layer.outerWrapperCount);
      const parent = open.at(-1)?.wrapper;
      if (parent) {
        parent.content.push(wrapper);
      } else {
        nested.push(wrapper);
      }
      open.push({ layer, wrapper });
    }
    const owner = open.at(-1)?.wrapper;
    if (!owner) {
      panic("A tracked revision path has no owner");
    }
    owner.content.push(...item.content);
  }
  return nested;
};

const nestInlineWrapperGroups = (
  items: readonly ParagraphContent[],
  groups: readonly InlineWrapperGroup[],
  hyperlinkIndices: WeakMap<Hyperlink, number>,
  revisionOuterWrapperCounts: WeakMap<TrackedRunWrapper, number>,
  ancestorsByWrapper: WeakMap<
    TrackedRunWrapper,
    readonly TrackedRevisionAncestor[]
  >,
): ParagraphContent[] => {
  const nested: ParagraphContent[] = [];
  for (const [index, group] of groups.entries()) {
    const slice = nestRevisionAncestors(
      items.slice(group.start, groups[index + 1]?.start ?? items.length),
      ancestorsByWrapper,
      revisionOuterWrapperCounts,
    );
    if (group.stack.length === 0) {
      nested.push(...slice);
      continue;
    }
    const origin = group.origin;
    let outerStack = group.stack;
    if (origin !== undefined) {
      const innerStack = group.stack.slice(origin.stackStart);
      let nestedInsideOrigin = false;
      for (const item of slice) {
        if (
          nestInsideHyperlink(
            item,
            innerStack,
            origin.hyperlinkIndex,
            hyperlinkIndices,
          )
        ) {
          nestedInsideOrigin = true;
        }
      }
      if (nestedInsideOrigin) {
        outerStack = group.stack.slice(0, origin.stackStart);
      }
    }
    if (outerStack.length === 0) {
      nested.push(...slice);
      continue;
    }
    nested.push(
      ...nestRevisionAwareInlineWrappers(
        slice,
        outerStack,
        revisionOuterWrapperCounts,
      ),
    );
  }
  const coalesced: ParagraphContent[] = [];
  for (const item of nested) {
    const previous = coalesced.at(-1);
    if (
      previous &&
      isRevisionWrapper(previous) &&
      isRevisionWrapper(item) &&
      previous.type === item.type &&
      JSON.stringify(previous.info) === JSON.stringify(item.info) &&
      revisionOuterWrapperCounts.get(previous) ===
        revisionOuterWrapperCounts.get(item)
    ) {
      previous.content.push(...item.content);
      continue;
    }
    coalesced.push(item);
  }
  return coalesced;
};

type StructuredCommentRangeScope = {
  openedBefore: ReadonlySet<number>;
  openedAfter: ReadonlySet<number>;
  paragraphOffsetBase: number;
  lastOffsetByCommentId: ReadonlyMap<number, number>;
};

function extractParagraphContent(
  originalParagraph: PMNode,
  // Parameter retained for signature compatibility with the call sites
  // threaded through tables/cells. The body no longer needs the counts
  // — `moveFrom`/`moveTo` round-trip is now driven by the explicit
  // `moveKind` mark attribute set by `toProseDoc`.
  _documentCounts?: TrackedChangeCounts,
  emptyHyperlinks?: NonNullable<ParagraphAttrs["_emptyHyperlinks"]>,
  textBoxAnchorMarkers?: Map<string, Run>,
  skipLeadingRenderedPageBreak = false,
  inheritedFormattingOverride?: RunFormattingContext,
  structuredCommentRangeScope?: StructuredCommentRangeScope,
): ParagraphContent[] {
  const paragraph = coalesceNoteReferenceOccurrences(originalParagraph);
  const content: ParagraphContent[] = [];
  const paragraphStyleContext =
    inheritedFormattingOverride === undefined &&
    paragraph.type.name === "paragraph"
      ? savedParagraphRunStyleContext(paragraph)
      : undefined;
  const formattingContext =
    inheritedFormattingOverride ??
    ({
      baseParagraphFormatting: paragraphStyleContext?.baseParagraphFormatting,
      inheritedFormatting: paragraphStyleContext?.paragraphFormatting,
      styleResolver: null,
    } satisfies RunFormattingContext);
  const sortedEmptyHyperlinks = (emptyHyperlinks ?? [])
    .map((attrs, order) => ({ attrs, order }))
    .toSorted(
      (left, right) =>
        left.attrs.offset - right.attrs.offset || left.order - right.order,
    );
  let nextEmptyHyperlink = 0;
  let leadingRenderedPageBreakPending = skipLeadingRenderedPageBreak;

  // The wrapper groups the emitted sequence is cut into, in document order.
  // The walk records boundaries and `nestInlineWrapperGroups` builds the
  // wrappers at the end: a revision or a hyperlink is only finished once the
  // walk has left it, and the nesting has to know which of them the group
  // holds whole.
  const wrapperGroups: InlineWrapperGroup[] = [{ start: 0, stack: [] }];
  let wrapperGroupKey = "";

  // Track current run being built
  let currentRun: Run | null = null;
  let currentMarksKey: string | null = null;
  let currentHyperlink: Hyperlink | null = null;
  let currentHyperlinkKey: string | null = null;
  let currentTrackedChange:
    | {
        type: "direct";
        key: string;
        wrapper: TrackedRunWrapper;
      }
    | {
        type: "hyperlink";
        key: string;
        wrapper: TrackedRunWrapper;
        hyperlink: Hyperlink;
        hyperlinkKey: string;
      }
    | undefined;
  const sourceRunOwners = new WeakMap<Run, number>();
  const sourceHyperlinkIndices = new WeakMap<Hyperlink, number>();
  const revisionOuterWrapperCounts = new WeakMap<TrackedRunWrapper, number>();
  const revisionAncestorsByWrapper = new WeakMap<
    TrackedRunWrapper,
    readonly TrackedRevisionAncestor[]
  >();
  const openedComments = new Set(
    structuredCommentRangeScope?.openedBefore ?? [],
  );
  // A mark-derived boundary has no ProseMirror node of its own. Keep the
  // source revision's ownership record until the following node gives us its
  // save position.
  let precedingTrackedCommentRangeBoundaries:
    | NonNullable<TrackedChangeMarkAttrs["_docxCommentRangeBoundaries"]>
    | null
    | undefined;
  const createIndexedHyperlink = (mark: Mark): Hyperlink => {
    const hyperlink = createHyperlink(mark);
    const index = expectHyperlinkMarkAttrs(mark)._docxHyperlinkIndex;
    if (typeof index === "number") {
      sourceHyperlinkIndices.set(hyperlink, index);
    }
    return hyperlink;
  };

  // A single comment id must round-trip to a single contiguous comment range.
  // Pre-compute the last offset at which each comment appears so the range
  // spans any interrupting node that drops the mark (a tracked-change run, or
  // an atom whose node spec can't carry the comment mark) instead of being
  // split into several ranges for one id — invalid OOXML that Word rejects as
  // unreadable content (eigenpal/docx-editor#927).
  const commentLastOffset = new Map<number, number>();
  let hasInlineSdt = false;
  paragraph.forEach((node, offset) => {
    hasInlineSdt ||= node.type.name === "sdt";
    for (const commentId of getCommentMarkIds(node.marks)) {
      commentLastOffset.set(commentId, offset);
    }
  });
  let structuredCommentLastOffset =
    structuredCommentRangeScope?.lastOffsetByCommentId ??
    new Map<number, number>();
  if (!structuredCommentRangeScope && hasInlineSdt) {
    const lastOffsetByCommentId = new Map<number, number>();
    paragraph.descendants((node, offset) => {
      for (const commentId of getCommentMarkIds(node.marks)) {
        lastOffsetByCommentId.set(commentId, offset);
      }
      return true;
    });
    structuredCommentLastOffset = lastOffsetByCommentId;
  }

  const flushCurrentInline = () => {
    if (currentRun) {
      content.push(currentRun);
      currentRun = null;
      currentMarksKey = null;
    }
    if (currentHyperlink) {
      content.push(currentHyperlink);
      currentHyperlink = null;
      currentHyperlinkKey = null;
    }
  };

  const appendDirectRun = (
    node: PMNode,
    run: Run,
    coalescePlainText = false,
  ): void => {
    // A run outside the open hyperlink follows it: close the hyperlink first,
    // or `flushCurrentInline` writes the run ahead of the hyperlink it follows.
    if (currentHyperlink) {
      flushCurrentInline();
    }
    const marksKey = getMarksKey(
      node.marks.filter((mark) => {
        if (mark.type.name !== RUN_IDENTITY_MARK_NAME) return true;
        const { emptyFormatting, preservedAttributes, preserved } =
          expectRunIdentityMarkAttrs(mark);
        // Empty-property presence belongs to the modeled formatting, not a run boundary.
        return (
          emptyFormatting !== true ||
          (preservedAttributes?.length ?? 0) > 0 ||
          (preserved?.children?.length ?? 0) > 0
        );
      }),
    );
    const ownerId = runIdentityId(node);
    const currentOwnerId = currentRun
      ? sourceRunOwners.get(currentRun)
      : undefined;
    const currentRunIsPlainText = currentRun?.content.every(isTextLeafContent);
    const joinsOwnedSourceRun =
      ownerId !== undefined &&
      ownerId === currentOwnerId &&
      currentRun !== null &&
      runsShareProperties(currentRun, run);
    const joinsOrdinaryText =
      coalescePlainText &&
      currentRun !== null &&
      runsShareProperties(currentRun, run) &&
      currentRunIsPlainText === true &&
      currentMarksKey === marksKey;

    if (currentRun && (joinsOwnedSourceRun || joinsOrdinaryText)) {
      if (joinsOrdinaryText) {
        for (const runContent of run.content) {
          if (runContent.type === "text") {
            appendTextToRun(currentRun, runContent.text);
          } else {
            currentRun.content.push(runContent);
          }
        }
      } else {
        currentRun.content.push(...run.content);
      }
      return;
    }
    if (currentRun) {
      content.push(currentRun);
    }
    currentRun = run;
    currentMarksKey = marksKey;
    rememberSourceRunOwner(run, node, sourceRunOwners);
  };

  const trackedBoundary = (node: PMNode) => {
    const boundaryInsertionMark = node.marks.find(
      (mark) => mark.type.name === "insertion",
    );
    const boundaryDeletionMark = node.marks.find(
      (mark) => mark.type.name === "deletion",
    );
    const boundaryChangeMark = boundaryDeletionMark ?? boundaryInsertionMark;
    if (!boundaryChangeMark) return undefined;

    const changeAttrs = expectTrackedChangeMarkAttrs(boundaryChangeMark);
    const info: TrackedChangeInfo = {
      id: changeAttrs.revisionId,
      author: changeAttrs.author || "Unknown",
      ...(changeAttrs.date ? { date: changeAttrs.date } : {}),
      ...(changeAttrs.utcDate
        ? {
            utcDate: {
              attribute: DATE_UTC_ATTRIBUTE,
              value: changeAttrs.utcDate,
            },
          }
        : {}),
      ...(changeAttrs.initials ? { initials: changeAttrs.initials } : {}),
    };
    let type: TrackedRunWrapper["type"];
    if (boundaryDeletionMark) {
      type = changeAttrs.moveKind === "moveFrom" ? "moveFrom" : "deletion";
    } else {
      type = changeAttrs.moveKind === "moveTo" ? "moveTo" : "insertion";
    }
    const revisionAncestors = enclosingInsertionAncestors({
      insertionMark: boundaryDeletionMark ? boundaryInsertionMark : undefined,
      ancestors: changeAttrs._docxRevisionAncestors ?? [],
      node,
    });
    const outerWrapperCount =
      changeAttrs._docxOuterWrapperCount ?? inlineWrapperStackOf(node).length;
    const trackedChangeKey = `${type}:${JSON.stringify(info)}:${outerWrapperCount}:${JSON.stringify(revisionAncestors)}:${JSON.stringify(changeAttrs._docxResolutionJoins ?? undefined)}`;
    return {
      changeAttrs,
      info,
      key: trackedChangeKey,
      outerWrapperCount,
      revisionAncestors,
      type,
    };
  };

  type TrackedBoundarySourceHost = "revision" | "indexed-hyperlink";

  const establishTrackedBoundaryOwner = (
    node: PMNode,
    sourceHost: TrackedBoundarySourceHost = "revision",
  ): void => {
    const boundary = trackedBoundary(node);
    if (!boundary) return;
    flushCurrentInline();
    const {
      changeAttrs,
      info,
      key,
      outerWrapperCount,
      revisionAncestors,
      type,
    } = boundary;
    const linkMark =
      sourceHost === "indexed-hyperlink"
        ? node.marks.find((mark) => mark.type.name === "hyperlink")
        : undefined;
    if (
      linkMark &&
      currentTrackedChange?.type === "hyperlink" &&
      currentTrackedChange.key === key &&
      currentTrackedChange.hyperlinkKey === getLinkKey(linkMark)
    ) {
      return;
    }
    if (
      !linkMark &&
      currentTrackedChange?.type === "direct" &&
      currentTrackedChange.key === key
    ) {
      return;
    }
    const hyperlink = linkMark ? createIndexedHyperlink(linkMark) : undefined;
    const wrapper = createTrackedRunWrapper({
      type,
      info,
      ...(hyperlink ? { child: hyperlink } : {}),
      resolutionJoins: changeAttrs._docxResolutionJoins ?? undefined,
    });
    revisionOuterWrapperCounts.set(wrapper, outerWrapperCount);
    revisionAncestorsByWrapper.set(wrapper, revisionAncestors);
    content.push(wrapper);
    if (hyperlink && linkMark) {
      currentTrackedChange = {
        type: "hyperlink",
        key,
        wrapper,
        hyperlink,
        hyperlinkKey: getLinkKey(linkMark),
      };
      return;
    }
    currentTrackedChange = { type: "direct", key, wrapper };
  };

  const syncCommentRanges = (node: PMNode, offset: number) => {
    // Simple field results and SDTs carry comments on their children. Complex
    // field results are Run[] and cannot carry range boundaries themselves, so
    // the field node owns the comment mark like the atomic field did.
    const ownsStructuredCommentCoverage =
      ((node.type.name === "structuredField" &&
        fieldCommentCoverage(expectFieldAttrs(node).fieldKind) ===
          "children") ||
        node.type.name === "sdt") &&
      node.childCount > 0;
    const nodeCommentIds = ownsStructuredCommentCoverage
      ? getCommentMarkIds(node.child(0).marks)
      : getCommentMarkIds(node.marks);
    const nodeTrackedBoundary = trackedBoundary(node);
    const sourceCommentRangeBoundaries = precedingTrackedCommentRangeBoundaries;
    const nodeCommentRangeBoundaries =
      nodeTrackedBoundary?.changeAttrs._docxCommentRangeBoundaries;
    precedingTrackedCommentRangeBoundaries = nodeCommentRangeBoundaries;

    // Close an open range only once this node is past the comment's last
    // occurrence; a comment that reappears later stays open so the range spans
    // the gap (eigenpal/docx-editor#927).
    const toClose: number[] = [];
    for (const commentId of openedComments) {
      const lastOffset = commentLastOffset.get(commentId) ?? offset;
      if (!nodeCommentIds.has(commentId) && lastOffset <= offset) {
        toClose.push(commentId);
      }
    }

    const toOpen: number[] = [];
    for (const commentId of nodeCommentIds) {
      if (!openedComments.has(commentId)) {
        toOpen.push(commentId);
      }
    }

    if (toClose.length === 0 && toOpen.length === 0) {
      return;
    }

    flushCurrentInline();
    for (const commentId of byCommentId(toClose)) {
      const fallbackOwner =
        nodeTrackedBoundary &&
        currentTrackedChange?.type === "direct" &&
        currentTrackedChange.key === nodeTrackedBoundary.key
          ? "revision"
          : "parent";
      const sourceOwnsBoundary =
        trackedCommentBoundaryOwner({
          boundaries: sourceCommentRangeBoundaries,
          type: "end",
          commentId,
          fallback: fallbackOwner,
        }) === "revision";
      const closingBoundaryOwner =
        currentTrackedChange?.type === "direct" && sourceOwnsBoundary
          ? currentTrackedChange.wrapper.content
          : content;
      closingBoundaryOwner.push({ type: "commentRangeEnd", id: commentId });
      openedComments.delete(commentId);
      // A boundary written beside the active wrapper ends it: following
      // content, even of the same revision, starts a new wrapper after the
      // boundary instead of being appended ahead of it.
      if (closingBoundaryOwner === content) currentTrackedChange = undefined;
    }
    // A hyperlink is a child of the tracked wrapper. Once a positional
    // boundary has been written beside that child, following linked content
    // must start a new owner rather than being appended ahead of the marker.
    if (currentTrackedChange?.type === "hyperlink") {
      currentTrackedChange = undefined;
    }
    for (const commentId of byCommentId(toOpen)) {
      // Text and inline atoms (images, breaks) read the same recorded owner.
      const owner = trackedCommentBoundaryOwner({
        boundaries: nodeCommentRangeBoundaries,
        type: "start",
        commentId,
        fallback: nodeTrackedBoundary ? "revision" : "parent",
      });
      if (owner === "revision") establishTrackedBoundaryOwner(node);
      const openingBoundaryOwner =
        owner === "revision" && currentTrackedChange
          ? currentTrackedChange.wrapper.content
          : content;
      openingBoundaryOwner.push({ type: "commentRangeStart", id: commentId });
      openedComments.add(commentId);
      if (openingBoundaryOwner === content) currentTrackedChange = undefined;
    }
  };

  const commentsAfterStructuredNode = (node: PMNode, offset: number) => {
    const candidates = new Set(openedComments);
    for (const commentId of getCommentMarkIds(node.marks)) {
      candidates.add(commentId);
    }
    node.descendants((descendant) => {
      for (const commentId of getCommentMarkIds(descendant.marks)) {
        candidates.add(commentId);
      }
      return true;
    });
    const after = new Set<number>();
    for (const commentId of candidates) {
      const lastOffset = structuredCommentLastOffset.get(commentId);
      const paragraphOffsetBase =
        structuredCommentRangeScope?.paragraphOffsetBase ?? 0;
      if (
        lastOffset !== undefined &&
        lastOffset >= paragraphOffsetBase + offset + node.nodeSize
      ) {
        after.add(commentId);
      }
    }
    return after;
  };

  const syncStructuredCommentExit = (node: PMNode, offset: number): void => {
    if (
      (node.type.name !== "structuredField" && node.type.name !== "sdt") ||
      node.childCount === 0
    ) {
      return;
    }
    const finalCommentIds =
      node.type.name === "sdt"
        ? commentsAfterStructuredNode(node, offset)
        : getCommentMarkIds(
            (fieldCommentCoverage(expectFieldAttrs(node).fieldKind) === "field"
              ? node
              : node.child(node.childCount - 1)
            ).marks,
          );
    openedComments.clear();
    for (const commentId of finalCommentIds) openedComments.add(commentId);
  };

  const flushEmptyHyperlinksThroughOffset = (offset: number): void => {
    while (nextEmptyHyperlink < sortedEmptyHyperlinks.length) {
      const item = sortedEmptyHyperlinks[nextEmptyHyperlink];
      if (!item || item.attrs.offset > offset) {
        break;
      }
      nextEmptyHyperlink += 1;
      flushCurrentInline();
      currentTrackedChange = undefined;
      content.push(createEmptyHyperlink(item.attrs));
    }
  };

  /**
   * Cut the emitted sequence where the wrapper the nodes sit inside changes.
   *
   * Nothing that spans nodes may span the cut: a run, a hyperlink and a
   * revision each sit inside one wrapper or outside it, never half in. The
   * comment ranges `syncCommentRanges` writes are cut with the rest, which
   * puts a range that opens or closes inside a wrapper inside it, as Word
   * writes it; a range marker says the same thing at either level, because the
   * wrapper is transparent and the position is unchanged.
   */
  const enterWrapperGroup = (node: PMNode): void => {
    const stack = inlineWrapperStackOf(node);
    const origin = inlineWrapperHyperlinkOriginOf(node);
    const key = [
      inlineWrapperStackKey(stack),
      origin?.hyperlinkIndex ?? "",
      origin?.stackStart ?? "",
    ].join("\u0000");
    if (key === wrapperGroupKey) {
      return;
    }
    flushCurrentInline();
    currentTrackedChange = undefined;
    wrapperGroupKey = key;
    wrapperGroups.push({
      start: content.length,
      stack,
      ...(origin ? { origin } : {}),
    });
  };

  const processInlineNode = (node: PMNode, offset: number): void => {
    if (
      node.type.name === "renderedPageBreak" &&
      leadingRenderedPageBreakPending
    ) {
      leadingRenderedPageBreakPending = false;
      return;
    }
    leadingRenderedPageBreakPending = false;
    enterWrapperGroup(node);

    if (
      node.type.name !== COMMENT_RANGE_BOUNDARY_NODE_NAME &&
      (node.type.name !== "sdt" || node.childCount === 0)
    ) {
      syncCommentRanges(node, offset);
    }

    const linkMark = node.marks.find((mark) => mark.type.name === "hyperlink");
    if (node.type.name === COMMENT_RANGE_BOUNDARY_NODE_NAME) {
      const { marker } = expectCommentRangeBoundaryAttrs(node);
      precedingTrackedCommentRangeBoundaries =
        trackedBoundary(node)?.changeAttrs._docxCommentRangeBoundaries;
      const tracked = node.marks.some(
        (mark) =>
          mark.type.name === "insertion" || mark.type.name === "deletion",
      );
      if (tracked) {
        flushCurrentInline();
        establishTrackedBoundaryOwner(node, "indexed-hyperlink");
        if (currentTrackedChange?.type === "hyperlink") {
          currentTrackedChange.hyperlink.children.push(marker);
        } else if (currentTrackedChange) {
          currentTrackedChange.wrapper.content.push(marker);
        } else {
          content.push(marker);
        }
      } else if (linkMark) {
        currentTrackedChange = undefined;
        const linkKey = getLinkKey(linkMark);
        if (!currentHyperlink || currentHyperlinkKey !== linkKey) {
          flushCurrentInline();
          currentHyperlink = createIndexedHyperlink(linkMark);
          currentHyperlinkKey = linkKey;
        }
        currentHyperlink.children.push(marker);
      } else {
        flushCurrentInline();
        currentTrackedChange = undefined;
        content.push(marker);
      }
      if (marker.type === "commentRangeStart") {
        openedComments.add(marker.id);
      } else {
        openedComments.delete(marker.id);
      }
      return;
    }

    if (node.type.name === "commentReference") {
      establishTrackedBoundaryOwner(node, "indexed-hyperlink");
      const reference = {
        type: "commentReference" as const,
        id: expectCommentReferenceAttrs(node).commentId,
      };
      const tracked = node.marks.some(
        (mark) =>
          mark.type.name === "insertion" || mark.type.name === "deletion",
      );
      if (tracked && currentTrackedChange) {
        flushCurrentInline();
        if (currentTrackedChange.type === "hyperlink") {
          currentTrackedChange.hyperlink.children.push(reference);
        } else {
          currentTrackedChange.wrapper.content.push(reference);
        }
      } else if (linkMark && !tracked) {
        currentTrackedChange = undefined;
        const linkKey = getLinkKey(linkMark);
        if (!currentHyperlink || currentHyperlinkKey !== linkKey) {
          flushCurrentInline();
          currentHyperlink = createIndexedHyperlink(linkMark);
          currentHyperlinkKey = linkKey;
        }
        currentHyperlink.children.push(reference);
      } else {
        flushCurrentInline();
        currentTrackedChange = undefined;
        content.push(reference);
      }
      return;
    }

    if (node.type.name === MOVE_RANGE_BOUNDARY_NODE_NAME) {
      // Cloned for the model, as the range-anchor branch below clones its
      // markers: the attrs hold this record for as long as the editor state
      // does, and the rebuilt document must not share it.
      const marker = { ...expectMoveRangeBoundaryAttrs(node) };
      const tracked = node.marks.some(
        (mark) =>
          mark.type.name === "insertion" || mark.type.name === "deletion",
      );
      if (linkMark && !isHyperlinkContent(marker)) {
        panic("A linked move boundary is not admitted by its hyperlink.");
      }
      if (tracked) {
        establishTrackedBoundaryOwner(node, "indexed-hyperlink");
        if (currentTrackedChange?.type === "hyperlink") {
          currentTrackedChange.hyperlink.children.push(marker);
        } else if (currentTrackedChange) {
          currentTrackedChange.wrapper.content.push(marker);
        } else {
          content.push(marker);
        }
      } else if (linkMark) {
        currentTrackedChange = undefined;
        const linkKey = getLinkKey(linkMark);
        if (!currentHyperlink || currentHyperlinkKey !== linkKey) {
          flushCurrentInline();
          currentHyperlink = createIndexedHyperlink(linkMark);
          currentHyperlinkKey = linkKey;
        }
        currentHyperlink.children.push(marker);
      } else {
        flushCurrentInline();
        currentTrackedChange = undefined;
        content.push(marker);
      }
      return;
    }

    // Ranges that span no content retain every marker in source order at the
    // anchor's own position. They are cloned because the attrs hold them for as
    // long as the editor state does, and the rebuilt document must not share a
    // record with it.
    if (node.type.name === RANGE_ANCHOR_NODE_NAME) {
      const { markers } = expectRangeAnchorAttrs(node);
      const copies = markers.map((marker) => ({ ...marker }));
      if (linkMark && !markers.every(isHyperlinkContent)) {
        panic(
          "A linked range anchor must contain boundaries its hyperlink admits.",
        );
      }
      const tracked = node.marks.some(
        (mark) =>
          mark.type.name === "insertion" || mark.type.name === "deletion",
      );
      if (tracked) {
        establishTrackedBoundaryOwner(node, "indexed-hyperlink");
        if (currentTrackedChange?.type === "hyperlink") {
          currentTrackedChange.hyperlink.children.push(...copies);
        } else if (currentTrackedChange) {
          currentTrackedChange.wrapper.content.push(...copies);
        } else {
          content.push(...copies);
        }
      } else if (linkMark) {
        currentTrackedChange = undefined;
        const linkKey = getLinkKey(linkMark);
        if (!currentHyperlink || currentHyperlinkKey !== linkKey) {
          flushCurrentInline();
          currentHyperlink = createIndexedHyperlink(linkMark);
          currentHyperlinkKey = linkKey;
        }
        currentHyperlink.children.push(...copies);
      } else {
        flushCurrentInline();
        currentTrackedChange = undefined;
        content.push(...copies);
      }
      return;
    }

    const noteRefMark = node.marks.find((m) => m.type.name === "footnoteRef");
    const insertionMark = node.marks.find((m) => m.type.name === "insertion");
    const deletionMark = node.marks.find((m) => m.type.name === "deletion");
    if (!insertionMark && !deletionMark) {
      currentTrackedChange = undefined;
    }
    let anchorRun: Run | undefined;
    if (node.type.name === "textBoxAnchor") {
      if (!textBoxAnchorMarkers) {
        flushCurrentInline();
        currentTrackedChange = undefined;
        return;
      }
      const { anchorId, _docxRunFormatting: carried } =
        expectTextBoxAnchorAttrs(node);
      if (textBoxAnchorMarkers.has(anchorId)) {
        flushCurrentInline();
        currentTrackedChange = undefined;
        return;
      }
      // The unique slot is consumed before serialization and prevents text
      // coalescing from crossing the pending text-box position.
      const anchorSlot = {
        type: "preservedXml" as const,
        xml: "",
        text: "",
      };
      const marker: Run = { type: "run", content: [anchorSlot] };
      // The `w:rPr` the anchor's run was read with, when it carries one: its
      // marks were rendered in the cascade the paragraph had then, and read
      // in a restyled paragraph's they would state the old look as direct
      // formatting.
      if (carried === undefined) {
        const formatting = getAtomRunFormattingFromMarks(
          node.marks,
          formattingContext,
        );
        if (formatting) {
          marker.formatting = formatting;
        }
      } else if (Object.keys(carried).length > 0) {
        marker.formatting = structuredClone(carried);
      }
      restoreRunRecord(marker, node.marks);
      textBoxAnchorMarkers.set(anchorId, marker);
      anchorRun = marker;
    }
    if (insertionMark || deletionMark) {
      // Finish any current content
      flushCurrentInline();

      // Text both inserted and deleted (a tracked deletion over a pending
      // insertion) is a deletion inside the insertion: `w:ins > w:del`, the
      // shape the parser reads back as a deletion whose ancestor is the
      // insertion. Written as the insertion alone, the deletion would be lost.
      const deletionLayer = deletionMark
        ? trackedRevisionLayerOf(deletionMark, node)
        : undefined;
      const insertionAttrs = insertionMark
        ? expectTrackedChangeMarkAttrs(insertionMark)
        : undefined;
      const insertionIsNestedInDeletion =
        deletionLayer !== undefined &&
        insertionAttrs?._docxRevisionAncestors?.some(
          ({ revisionId, type }) =>
            revisionId === deletionLayer.revisionId &&
            type === deletionLayer.type,
        ) === true;
      const changeMark =
        insertionIsNestedInDeletion && insertionMark
          ? insertionMark
          : (deletionMark ?? insertionMark);
      if (!changeMark) {
        return;
      }
      const changeAttrs = expectTrackedChangeMarkAttrs(changeMark);
      // A deletion read from a package carries the formatting its text had
      // without the paragraph mark's (`_historicalFormatting`), so the
      // baseline it is reconciled against is the same one.
      const runFormattingContext =
        changeMark === deletionMark && changeAttrs._historicalFormatting
          ? {
              ...formattingContext,
              inheritedFormatting:
                formattingContext.baseParagraphFormatting ??
                formattingContext.inheritedFormatting,
            }
          : formattingContext;
      const revisionAncestors = enclosingInsertionAncestors({
        insertionMark: changeMark === deletionMark ? insertionMark : undefined,
        ancestors: changeAttrs._docxRevisionAncestors ?? [],
        node,
      });
      // Filter out the tracked change mark for text formatting extraction
      const otherMarks = node.marks.filter(
        (m) => m.type.name !== "insertion" && m.type.name !== "deletion",
      );
      const info: TrackedChangeInfo = {
        id: changeAttrs.revisionId,
        author: changeAttrs.author || "Unknown",
      };
      if (changeAttrs.date) {
        info.date = changeAttrs.date;
      }
      if (changeAttrs.utcDate) {
        info.utcDate = {
          attribute: DATE_UTC_ATTRIBUTE,
          value: changeAttrs.utcDate,
        };
      }
      if (changeAttrs.initials) {
        info.initials = changeAttrs.initials;
      }
      // The mark itself records whether it originated as a
      // `w:moveTo` / `w:moveFrom`. The previous "is there both an
      // insertion AND a deletion with the same revisionId somewhere
      // in the document?" heuristic was unsound: OOXML doesn't
      // require `w:moveFrom`/`w:moveTo` to share `w:id` (they
      // typically don't), and unrelated `w:ins w:id="5"` /
      // `w:del w:id="5"` from different reviewers would coincidentally
      // fuse into a phantom move pair.
      let type: TrackedRunWrapper["type"];
      if (changeMark === insertionMark) {
        type = changeAttrs.moveKind === "moveTo" ? "moveTo" : "insertion";
      } else {
        type = changeAttrs.moveKind === "moveFrom" ? "moveFrom" : "deletion";
      }
      const outerWrapperCount =
        changeAttrs._docxOuterWrapperCount ?? inlineWrapperStackOf(node).length;
      const trackedChangeKey = `${type}:${JSON.stringify(info)}:${outerWrapperCount}:${JSON.stringify(revisionAncestors)}:${JSON.stringify(changeAttrs._docxResolutionJoins ?? undefined)}`;
      if (linkMark) {
        const linkKey = getLinkKey(linkMark);
        if (
          !currentTrackedChange ||
          currentTrackedChange.type !== "hyperlink" ||
          currentTrackedChange.key !== trackedChangeKey ||
          currentTrackedChange.hyperlinkKey !== linkKey
        ) {
          const hyperlink = createIndexedHyperlink(linkMark);
          const wrapper = createTrackedRunWrapper({
            type,
            info,
            child: hyperlink,
            resolutionJoins: changeAttrs._docxResolutionJoins ?? undefined,
          });
          revisionOuterWrapperCounts.set(wrapper, outerWrapperCount);
          revisionAncestorsByWrapper.set(wrapper, revisionAncestors);
          content.push(wrapper);
          currentTrackedChange = {
            type: "hyperlink",
            key: trackedChangeKey,
            wrapper,
            hyperlink,
            hyperlinkKey: linkKey,
          };
        }

        if (currentTrackedChange.type !== "hyperlink") {
          panic("A tracked hyperlink lost its serialization parent");
        }
        if (node.type.name === "bookmarkBoundary") {
          addNodeToHyperlink({
            ...formattingContext,
            hyperlink: currentTrackedChange.hyperlink,
            node,
            sourceRunOwners,
          });
          return;
        }

        // Inside the link as well as inside the wrapper: a capture authored
        // in a tracked, linked range is accepted and rejected with both, and
        // `CT_R` admits none of the elements this level holds.
        if (isInlineLevelPreservedXml(node)) {
          currentTrackedChange.hyperlink.children.push(
            createPreservedInline(node),
          );
          return;
        }
        const run =
          anchorRun ??
          createTrackedChangeRun({
            ...runFormattingContext,
            marks: otherMarks,
            node,
          });
        if (run) {
          appendRunToHyperlink(
            currentTrackedChange.hyperlink,
            run,
            node,
            sourceRunOwners,
          );
        }
        return;
      }

      if (
        !currentTrackedChange ||
        currentTrackedChange.type !== "direct" ||
        currentTrackedChange.key !== trackedChangeKey
      ) {
        const wrapper = createTrackedRunWrapper({
          type,
          info,
          resolutionJoins: changeAttrs._docxResolutionJoins ?? undefined,
        });
        revisionOuterWrapperCounts.set(wrapper, outerWrapperCount);
        revisionAncestorsByWrapper.set(wrapper, revisionAncestors);
        content.push(wrapper);
        currentTrackedChange = {
          type: "direct",
          key: trackedChangeKey,
          wrapper,
        };
      }
      if (node.type.name === "bookmarkBoundary") {
        currentTrackedChange.wrapper.content.push(
          bookmarkMarkerFromAttrs(expectBookmarkBoundaryAttrs(node)),
        );
        return;
      }
      if (node.type.name === "field" || node.type.name === "structuredField") {
        currentTrackedChange.wrapper.content.push(
          createFieldFromNode(node, {
            ...formattingContext,
            marks: otherMarks,
            textBoxAnchorMarkers,
          }),
        );
        return;
      }
      if (node.type.name === "math") {
        currentTrackedChange.wrapper.content.push(createMathFromNode(node));
        return;
      }
      // Inside the wrapper, not beside it: markup lifted out of a `w:ins` is
      // markup the reviewer no longer accepts or rejects with the change.
      if (isInlineLevelPreservedXml(node)) {
        currentTrackedChange.wrapper.content.push(createPreservedInline(node));
        return;
      }
      const run =
        anchorRun ??
        createTrackedChangeRun({
          ...runFormattingContext,
          marks: otherMarks,
          node,
        });
      if (run) {
        appendRunToTrackedWrapper(
          currentTrackedChange.wrapper,
          run,
          node,
          sourceRunOwners,
        );
      }
      return;
    }

    const ownedRun = linkMark
      ? null
      : (anchorRun ??
        (runIdentityId(node) === undefined
          ? null
          : createTrackedChangeRun({
              ...formattingContext,
              marks: node.marks,
              node,
            })));
    if (ownedRun) {
      appendDirectRun(node, ownedRun, node.isText);
      return;
    }

    // A tracked note reference must reach the branch above so it stays inside
    // the w:ins/w:del wrapper. Plain references serialize directly.
    if (noteRefMark && !linkMark) {
      flushCurrentInline();
      content.push(
        createNoteReferenceRun(noteRefMark, node.marks, formattingContext),
      );
      return;
    }

    const fieldUnderLink =
      node.type.name === "field" || node.type.name === "structuredField";
    if (linkMark && fieldUnderLink) {
      // A complex field the link holds whole, such as a table of contents
      // entry's page number, goes back inside the link. A simple field has no
      // place in a link and stands beside it.
      const field = createFieldFromNode(node, {
        ...formattingContext,
        marks: node.marks,
        textBoxAnchorMarkers,
      });
      if (field.type === "complexField") {
        const linkKey = getLinkKey(linkMark);
        if (!currentHyperlink || currentHyperlinkKey !== linkKey) {
          flushCurrentInline();
          currentHyperlink = createIndexedHyperlink(linkMark);
          currentHyperlinkKey = linkKey;
        }
        currentHyperlink.children.push(field);
        syncStructuredCommentExit(node, offset);
        return;
      }
    }
    if (linkMark && !fieldUnderLink) {
      // Start or continue hyperlink
      const linkKey = getLinkKey(linkMark);

      if (currentHyperlink && currentHyperlinkKey === linkKey) {
        // Continue current hyperlink
      } else {
        // Finish previous content
        flushCurrentInline();

        // Start new hyperlink
        currentHyperlink = createIndexedHyperlink(linkMark);
        currentHyperlinkKey = linkKey;
      }
      if (anchorRun) {
        appendRunToHyperlink(
          currentHyperlink,
          anchorRun,
          node,
          sourceRunOwners,
        );
      } else {
        addNodeToHyperlink({
          ...formattingContext,
          hyperlink: currentHyperlink,
          node,
          sourceRunOwners,
        });
      }
      return;
    }

    // Not in hyperlink - finish any current hyperlink
    if (currentHyperlink) {
      flushCurrentInline();
    }

    // Handle node types
    if (node.type.name === "bookmarkBoundary") {
      flushCurrentInline();
      content.push(bookmarkMarkerFromAttrs(expectBookmarkBoundaryAttrs(node)));
    } else if (node.isText) {
      appendDirectRun(
        node,
        createRunFromText({
          ...formattingContext,
          marks: node.marks,
          text: node.text || "",
        }),
        true,
      );
    } else if (node.type.name === "pageBreakRun") {
      const { clear } = expectPageBreakRunAttrs(node);
      appendDirectRun(
        node,
        createPageBreakCarrierRun({
          ...formattingContext,
          clear,
          marks: node.marks,
        }),
      );
    } else if (node.type.name === "noteMarker") {
      flushCurrentInline();
      appendDirectRun(
        node,
        createNoteMarkerRun({ node, marks: node.marks, formattingContext }),
      );
    } else if (node.type.name === "symbol") {
      flushCurrentInline();
      content.push(createSymbolRun(node, node.marks, formattingContext));
    } else if (node.type.name === "preservedXml") {
      flushCurrentInline();
      content.push(
        isInlineLevelPreservedXml(node)
          ? createPreservedInline(node)
          : createPreservedXmlRun(node, node.marks, formattingContext),
      );
    } else if (node.type.name === "hardBreak") {
      // Hard break ends current run
      flushCurrentInline();
      content.push(
        createBreakRun(
          expectHardBreakAttrs(node),
          node.marks,
          formattingContext,
        ),
      );
    } else if (node.type.name === "image") {
      // Image ends current run
      flushCurrentInline();
      content.push(createImageRun(node));
    } else if (node.type.name === "shape") {
      // Shape ends current run
      flushCurrentInline();
      content.push(createShapeRun(node));
    } else if (node.type.name === "tab") {
      // Tab ends current run
      flushCurrentInline();
      content.push(createTabRun(node, node.marks, formattingContext));
    } else if (node.type.name === "renderedPageBreak") {
      flushCurrentInline();
      content.push(createRenderedPageBreakRun());
    } else if (
      node.type.name === "field" ||
      node.type.name === "structuredField"
    ) {
      // Field ends current run and emits a field content item
      flushCurrentInline();
      content.push(
        createFieldFromNode(node, {
          ...formattingContext,
          marks: node.marks,
          textBoxAnchorMarkers,
        }),
      );
      syncStructuredCommentExit(node, offset);
    } else if (node.type.name === "sdt") {
      // SDT ends current run and emits an InlineSdt content item
      flushCurrentInline();
      content.push(
        createInlineSdtFromNode({
          node,
          paragraphOffsetBase:
            (structuredCommentRangeScope?.paragraphOffsetBase ?? 0) +
            offset +
            1,
          lastOffsetByCommentId: structuredCommentLastOffset,
          ...(textBoxAnchorMarkers === undefined
            ? {}
            : { textBoxAnchorMarkers }),
          formattingContext,
          openedBefore: openedComments,
          openedAfter: commentsAfterStructuredNode(node, offset),
        }),
      );
      syncStructuredCommentExit(node, offset);
    } else if (node.type.name === "math") {
      // Math ends current run and emits a MathEquation content item
      flushCurrentInline();
      content.push(createMathFromNode(node));
    }
  };

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  paragraph.forEach((node, offset) => {
    flushEmptyHyperlinksThroughOffset(offset);

    if (node.isText && node.text) {
      let consumed = 0;
      const textEndOffset = offset + node.nodeSize;
      while (nextEmptyHyperlink < sortedEmptyHyperlinks.length) {
        const item = sortedEmptyHyperlinks[nextEmptyHyperlink];
        if (!item || item.attrs.offset >= textEndOffset) {
          break;
        }

        const splitOffset = Math.max(item.attrs.offset - offset, consumed);
        const segment = node.text.slice(consumed, splitOffset);
        if (segment) {
          processInlineNode(node.type.schema.text(segment, node.marks), offset);
        }
        flushCurrentInline();
        content.push(createEmptyHyperlink(item.attrs));
        nextEmptyHyperlink += 1;
        consumed = splitOffset;
      }

      const remainder = node.text.slice(consumed);
      if (remainder) {
        processInlineNode(node.type.schema.text(remainder, node.marks), offset);
      }
      return;
    }

    processInlineNode(node, offset);
  });

  flushEmptyHyperlinksThroughOffset(Number.POSITIVE_INFINITY);

  // Don't forget the last run/hyperlink
  flushCurrentInline();
  for (const commentId of byCommentId(openedComments)) {
    if (structuredCommentRangeScope?.openedAfter.has(commentId)) {
      continue;
    }
    const closingBoundaryOwner =
      currentTrackedChange?.type === "direct" &&
      trackedCommentBoundaryOwner({
        boundaries: precedingTrackedCommentRangeBoundaries,
        type: "end",
        commentId,
        fallback: "parent",
      }) === "revision"
        ? currentTrackedChange.wrapper.content
        : content;
    closingBoundaryOwner.push({ type: "commentRangeEnd", id: commentId });
  }

  return nestInlineWrapperGroups(
    content,
    wrapperGroups,
    sourceHyperlinkIndices,
    revisionOuterWrapperCounts,
    revisionAncestorsByWrapper,
  );
}

type CreateTrackedChangeRunOptions = RunFormattingContext & {
  marks: readonly Mark[];
  node: PMNode;
};

function createTrackedChangeRun({
  baseParagraphFormatting,
  inheritedFormatting,
  marks,
  node,
  styleResolver,
}: CreateTrackedChangeRunOptions): Run | null {
  const formattingContext = {
    baseParagraphFormatting,
    inheritedFormatting,
    styleResolver,
  };
  const noteRefMark = marks.find((mark) => mark.type.name === "footnoteRef");
  let run: Run | null = null;
  if (noteRefMark) {
    run = createNoteReferenceRun(noteRefMark, marks, formattingContext);
  } else if (node.isText) {
    const formatting = marksToTextFormatting(marks, formattingContext);
    run = {
      type: "run",
      content: node.text ? textLeafRunContent(node.text, marks) : [],
      ...(Object.keys(formatting).length > 0 ? { formatting } : {}),
    };
    restoreRunRecord(run, marks);
  } else if (node.type.name === "symbol") {
    run = createSymbolRun(node, marks, formattingContext);
  } else if (node.type.name === "noteMarker") {
    run = createNoteMarkerRun({ node, marks, formattingContext });
  } else if (node.type.name === "preservedXml") {
    run = createPreservedXmlRun(node, marks, formattingContext);
  } else if (node.type.name === "hardBreak") {
    run = createBreakRun(expectHardBreakAttrs(node), marks, formattingContext);
  } else if (node.type.name === "pageBreakRun") {
    const { clear } = expectPageBreakRunAttrs(node);
    run = createPageBreakCarrierRun({ ...formattingContext, clear, marks });
  } else if (node.type.name === "image") {
    run = createImageRun(node);
  } else if (node.type.name === "shape") {
    run = createShapeRun(node);
  } else if (node.type.name === "tab") {
    run = createTabRun(node, marks, formattingContext);
  } else if (node.type.name === "renderedPageBreak") {
    run = createRenderedPageBreakRun();
  }

  if (!run || runIdentityId(node) === undefined) {
    return run;
  }
  if (
    node.type.name === "image" ||
    node.type.name === "shape" ||
    node.type.name === "renderedPageBreak"
  ) {
    const formatting = getRunFormattingFromMarks(marks, formattingContext);
    if (formatting) {
      run.formatting = formatting;
    }
    restoreRunRecord(run, marks);
  }
  return run;
}

function createEmptyHyperlink(
  attrs: NonNullable<ParagraphAttrs["_emptyHyperlinks"]>[number],
): Hyperlink {
  const hyperlink: Hyperlink = { type: "hyperlink", children: [] };
  if (attrs.href !== undefined) {
    hyperlink.href = attrs.href;
  }
  if (attrs.anchor !== undefined) {
    hyperlink.anchor = attrs.anchor;
  }
  if (attrs.tooltip !== undefined) {
    hyperlink.tooltip = attrs.tooltip;
  }
  if (attrs.rId !== undefined) {
    hyperlink.rId = attrs.rId;
  }
  if (attrs.target !== undefined) {
    hyperlink.target = attrs.target;
  }
  if (attrs.history !== undefined) {
    hyperlink.history = attrs.history;
  }
  if (attrs.docLocation !== undefined) {
    hyperlink.docLocation = attrs.docLocation;
  }
  for (const stack of attrs._docxEmptyWrapperStacks ?? []) {
    hyperlink.children.push(nestInlineWrappers(stack, []));
  }
  return hyperlink;
}

function getCommentMarkIds(marks: readonly Mark[]): Set<number> {
  const commentIds = new Set<number>();
  for (const mark of marks) {
    if (mark.type.name !== "comment") continue;
    const attrs = expectCommentMarkAttrs(mark);
    // A point comment only shows on its neighbouring text: it saves as the
    // bare reference it was, not as a range over that text.
    if (attrs.point !== true) commentIds.add(attrs.commentId);
  }
  return commentIds;
}

type TrackedChangeCounts = {
  insertionById: Map<number, number>;
  deletionById: Map<number, number>;
};

/**
 * Build document-wide tracked change counts by scanning all nodes.
 * Used for cross-paragraph move pair detection (moveFrom in one paragraph,
 * moveTo in another).
 */
function buildDocumentTrackedChangeCounts(pmDoc: PMNode): TrackedChangeCounts {
  const insertionById = new Map<number, number>();
  const deletionById = new Map<number, number>();

  pmDoc.descendants((node) => {
    const insertionMark = node.marks.find((m) => m.type.name === "insertion");
    const deletionMark = node.marks.find((m) => m.type.name === "deletion");

    if (insertionMark) {
      const { revisionId } = expectTrackedChangeMarkAttrs(insertionMark);
      insertionById.set(revisionId, (insertionById.get(revisionId) ?? 0) + 1);
    }
    if (deletionMark) {
      const { revisionId } = expectTrackedChangeMarkAttrs(deletionMark);
      deletionById.set(revisionId, (deletionById.get(revisionId) ?? 0) + 1);
    }
  });

  return { insertionById, deletionById };
}

/**
 * Create a unique key for a link mark
 */
function getLinkKey(mark: Mark): string {
  return JSON.stringify(expectHyperlinkMarkAttrs(mark));
}

/**
 * Create a unique key for a set of marks (excluding hyperlink)
 */
function getMarksKey(marks: readonly Mark[]): string {
  // A hyphen element is run content, so it is no run boundary either.
  const nonLinkMarks = marks.filter(
    (m) =>
      m.type.name !== "hyperlink" && m.type.name !== HYPHEN_ELEMENT_MARK_NAME,
  );
  if (nonLinkMarks.length === 0) {
    return "";
  }

  return nonLinkMarks
    .map((m) => `${m.type.name}:${JSON.stringify(m.attrs)}`)
    .toSorted()
    .join("|");
}

/**
 * Create a Hyperlink from a link mark
 */
function createHyperlink(linkMark: Mark): Hyperlink {
  const attrs = expectHyperlinkMarkAttrs(linkMark);
  const href = attrs.href;
  const metadata = {
    ...(attrs.tooltip === undefined ? {} : { tooltip: attrs.tooltip }),
    ...(attrs.target === undefined ? {} : { target: attrs.target }),
    ...(attrs.history === undefined ? {} : { history: attrs.history }),
    ...(attrs.docLocation === undefined
      ? {}
      : { docLocation: attrs.docLocation }),
  };
  // Internal bookmark links use the anchor property in OOXML
  if (href.startsWith("#")) {
    return {
      type: "hyperlink",
      anchor: href.slice(1),
      ...metadata,
      children: [],
    };
  }
  const hyperlink: Hyperlink = {
    type: "hyperlink",
    href,
    ...(attrs.anchor === undefined ? {} : { anchor: attrs.anchor }),
    ...metadata,
    children: [],
  };
  if (attrs.rId) {
    hyperlink.rId = attrs.rId;
  }
  return hyperlink;
}

/**
 * Add a node to a hyperlink
 */
type AddNodeToHyperlinkOptions = RunFormattingContext & {
  hyperlink: Hyperlink;
  node: PMNode;
  sourceRunOwners: WeakMap<Run, number>;
};

function addNodeToHyperlink({
  baseParagraphFormatting,
  hyperlink,
  inheritedFormatting,
  node,
  sourceRunOwners,
  styleResolver,
}: AddNodeToHyperlinkOptions): void {
  if (node.type.name === "bookmarkBoundary") {
    hyperlink.children.push(
      bookmarkMarkerFromAttrs(expectBookmarkBoundaryAttrs(node)),
    );
    return;
  }
  const formattingContext = {
    baseParagraphFormatting,
    inheritedFormatting,
    styleResolver,
  };
  const nonLinkMarks = node.marks.filter(
    (mark) => mark.type.name !== "hyperlink",
  );
  const ownedRun =
    runIdentityId(node) === undefined
      ? null
      : createTrackedChangeRun({
          ...formattingContext,
          marks: nonLinkMarks,
          node,
        });
  if (ownedRun) {
    appendRunToHyperlink(hyperlink, ownedRun, node, sourceRunOwners);
    return;
  }

  const noteRefMark = node.marks.find((m) => m.type.name === "footnoteRef");
  if (noteRefMark) {
    hyperlink.children.push(
      createNoteReferenceRun(noteRefMark, node.marks, {
        baseParagraphFormatting,
        inheritedFormatting,
        styleResolver,
      }),
    );
    return;
  }

  if (node.isText && node.text) {
    const run = createRunFromText({
      baseParagraphFormatting,
      inheritedFormatting,
      marks: nonLinkMarks,
      styleResolver,
      text: node.text,
    });
    hyperlink.children.push(run);
    return;
  }

  if (node.type.name === "noteMarker") {
    hyperlink.children.push(
      createNoteMarkerRun({ node, marks: nonLinkMarks, formattingContext }),
    );
    return;
  }

  if (node.type.name === "symbol") {
    hyperlink.children.push(
      createSymbolRun(node, nonLinkMarks, {
        baseParagraphFormatting,
        inheritedFormatting,
        styleResolver,
      }),
    );
    return;
  }

  if (node.type.name === "preservedXml") {
    // The atom records the level it was read at, and the two go back to
    // different places: `w:ruby` is a run child and `w:permStart` is a link
    // child, because `CT_Hyperlink` admits the second and `CT_R` does not.
    hyperlink.children.push(
      isInlineLevelPreservedXml(node)
        ? createPreservedInline(node)
        : createPreservedXmlRun(node, nonLinkMarks, {
            baseParagraphFormatting,
            inheritedFormatting,
            styleResolver,
          }),
    );
    return;
  }

  if (node.type.name === "hardBreak") {
    hyperlink.children.push(
      createBreakRun(expectHardBreakAttrs(node), nonLinkMarks, {
        baseParagraphFormatting,
        inheritedFormatting,
        styleResolver,
      }),
    );
    return;
  }

  if (node.type.name === "pageBreakRun") {
    const { clear } = expectPageBreakRunAttrs(node);
    hyperlink.children.push(
      createPageBreakCarrierRun({
        ...formattingContext,
        clear,
        marks: nonLinkMarks,
      }),
    );
    return;
  }

  if (node.type.name === "tab") {
    hyperlink.children.push(
      createTabRun(node, nonLinkMarks, {
        baseParagraphFormatting,
        inheritedFormatting,
        styleResolver,
      }),
    );
    return;
  }

  if (node.type.name === "renderedPageBreak") {
    hyperlink.children.push(createRenderedPageBreakRun());
    return;
  }

  if (node.type.name === "image") {
    hyperlink.children.push(createImageRun(node));
    return;
  }

  if (node.type.name === "shape") {
    hyperlink.children.push(createShapeRun(node));
  }
}

function getNoteReferenceVertAlign(
  noteAttrs: ReturnType<typeof expectFootnoteRefMarkAttrs>,
  marks: readonly Mark[],
): "baseline" | "superscript" | "subscript" | undefined {
  if (marks.some((mark) => mark.type.name === "subscript")) {
    return "subscript";
  }
  if (marks.some((mark) => mark.type.name === "superscript")) {
    return "superscript";
  }
  if (
    noteAttrs.vertAlign === "baseline" ||
    noteAttrs.vertAlign === "superscript"
  ) {
    return noteAttrs.vertAlign;
  }
  return undefined;
}

function createNoteReferenceRun(
  noteRefMark: Mark,
  marks: readonly Mark[],
  formattingContext?: MarksToTextFormattingOptions,
): Run {
  const noteAttrs = expectFootnoteRefMarkAttrs(noteRefMark);
  const noteType =
    noteAttrs.noteType === "endnote" ? "endnoteRef" : "footnoteRef";
  const noteId =
    typeof noteAttrs.id === "string"
      ? Number.parseInt(noteAttrs.id, 10) || 0
      : noteAttrs.id;
  const noteRef: NoteReferenceContent = {
    type: noteType,
    id: noteId,
  };
  if (noteAttrs.customMarkFollows !== undefined) {
    noteRef.customMarkFollows = noteAttrs.customMarkFollows;
  }
  const run: Run = {
    type: "run",
    content: [noteRef],
  };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  const vertAlign = getNoteReferenceVertAlign(noteAttrs, marks);
  if (formatting) {
    run.formatting = formatting;
  }
  if (
    vertAlign &&
    formatting?.vertAlign === undefined &&
    formatting?.styleId === undefined
  ) {
    run.formatting = { ...formatting, vertAlign };
  }
  restoreRunRecord(run, marks);
  return run;
}

/**
 * The run content one ProseMirror text leaf writes.
 *
 * Text by default; a leaf carrying the hyphen-element mark writes its
 * carriers back as the elements they were read from.
 */
function textLeafRunContent(
  text: string,
  marks: readonly Mark[],
): RunContent[] {
  if (marks.some(({ type }) => type.name === HYPHEN_ELEMENT_MARK_NAME)) {
    return hyphenElementRunContent(text);
  }
  return [{ type: "text", text }];
}

/** Content an ordinary text run may hold and still join the next text leaf. */
function isTextLeafContent(content: RunContent): boolean {
  return (
    content.type === "text" ||
    content.type === "softHyphen" ||
    content.type === "noBreakHyphen"
  );
}

/**
 * Create a Run from text and marks
 */
type CreateRunFromTextOptions = RunFormattingContext & {
  marks: readonly Mark[];
  text: string;
};

function createRunFromText({
  baseParagraphFormatting,
  inheritedFormatting,
  marks,
  styleResolver,
  text,
}: CreateRunFromTextOptions): Run {
  const formatting = getRunFormattingFromMarks(marks, {
    baseParagraphFormatting,
    inheritedFormatting,
    styleResolver,
  });
  const run: Run = { type: "run", content: textLeafRunContent(text, marks) };
  if (formatting) {
    run.formatting = formatting;
  }
  restoreRunRecord(run, marks);
  return run;
}

function createSymbolRun(
  node: PMNode,
  marks: readonly Mark[],
  formattingContext?: MarksToTextFormattingOptions,
): Run {
  const { font, char } = expectSymbolAttrs(node);
  const symbolContent: SymbolContent = { type: "symbol", font, char };
  const run: Run = { type: "run", content: [symbolContent] };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  if (formatting) {
    run.formatting = formatting;
  }
  restoreRunRecord(run, marks);
  return run;
}

/**
 * Whether the atom's markup is a paragraph child rather than a run child.
 *
 * The two are the same node in the editor and different elements in the file:
 * `w:ruby` has to go back inside a `w:r` and `w:permStart` may not, because
 * the schema admits no such child of a run and Word reports the package as
 * unreadable content.
 */
const isInlineLevelPreservedXml = (node: PMNode): boolean =>
  node.type.name === "preservedXml" &&
  expectPreservedXmlAttrs(node).level === PRESERVED_XML_LEVELS.inline;

/** The paragraph-level capture an inline-level atom writes back. */
const createPreservedInline = (node: PMNode): PreservedInline => {
  const { xml, text, foldedListNumber } = expectPreservedXmlAttrs(node);
  return foldedListNumber
    ? { type: "preservedInline", xml, text, foldedListNumber }
    : { type: "preservedInline", xml, text };
};

type CreateNoteMarkerRunOptions = {
  node: PMNode;
  marks: readonly Mark[];
  formattingContext?: MarksToTextFormattingOptions | undefined;
};

/** Rebuild the authored automatic mark and its run properties from the atom. */
const createNoteMarkerRun = ({
  node,
  marks,
  formattingContext,
}: CreateNoteMarkerRunOptions): Run => {
  const { kind } = expectNoteMarkerAttrs(node);
  const run: Run = { type: "run", content: [{ type: "noteMarker", kind }] };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  if (formatting) run.formatting = formatting;
  restoreRunRecord(run, marks);
  return run;
};

/**
 * Rebuild the run around a preserved child. The markup is opaque and comes
 * back byte for byte; only the run properties around it are rebuilt from the
 * atom's marks, exactly as for a symbol.
 */
function createPreservedXmlRun(
  node: PMNode,
  marks: readonly Mark[],
  formattingContext?: MarksToTextFormattingOptions,
): Run {
  const { xml, text } = expectPreservedXmlAttrs(node);
  const run: Run = {
    type: "run",
    content: [{ type: "preservedXml", xml, text }],
  };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  if (formatting) {
    run.formatting = formatting;
  }
  restoreRunRecord(run, marks);
  return run;
}

/**
 * Put back everything about the authored `w:r` that the marks still carry:
 * its property revision, its attribute remainder and its `w:rPr` sink.
 *
 * One helper for the three, called at every site that builds a run, because a
 * site that restored two of them would write a `w:r` that has lost the third
 * without anything saying so. A leaf with no identity mark produces a run with
 * neither remainder nor sink, which is what typed text is.
 */
function restoreRunRecord(run: Run, marks: readonly Mark[]): void {
  const changeMark = marks.find(
    (mark) => mark.type.name === "runPropertyChange",
  );
  if (changeMark) {
    const { changes } = expectRunPropertyChangeMarkAttrs(changeMark);
    if (changes.length > 0) {
      run.propertyChanges = [...changes];
    }
  }

  const identityMark = marks.find(
    (mark) => mark.type.name === RUN_IDENTITY_MARK_NAME,
  );
  if (!identityMark) {
    return;
  }
  const { preservedAttributes, preserved, emptyFormatting } =
    expectRunIdentityMarkAttrs(identityMark);
  if (preservedAttributes && preservedAttributes.length > 0) {
    run.preservedAttributes = preservedAttributes.map(
      canonicalPreservedAttribute,
    );
  }
  if (preserved && (preserved.children?.length ?? 0) > 0) {
    run.formatting = { ...run.formatting, preserved };
  }
  if (emptyFormatting && run.formatting === undefined) {
    run.formatting = {};
  }
}

function getRunFormattingFromMarks(
  marks: readonly Mark[] | undefined,
  options?: MarksToTextFormattingOptions,
): TextFormatting | undefined {
  if (!marks || (marks.length === 0 && !options)) {
    return undefined;
  }

  const formatting = marksToTextFormatting(marks, options);
  return Object.keys(formatting).length > 0 ? formatting : undefined;
}

function getAtomRunFormattingFromMarks(
  marks: readonly Mark[] | undefined,
  options?: MarksToTextFormattingOptions,
): TextFormatting | undefined {
  if (!marks?.some(({ type }) => RUN_FORMATTING_MARK_NAMES.has(type.name))) {
    return undefined;
  }
  return getRunFormattingFromMarks(marks, options);
}

/**
 * Append text to an existing run
 */
function appendTextToRun(run: Run, text: string): void {
  const lastContent = run.content.at(-1);
  if (lastContent && lastContent.type === "text") {
    lastContent.text += text;
  } else {
    run.content.push({ type: "text", text });
  }
}

function runsShareProperties(left: Run, right: Run): boolean {
  return (
    canonicalJson({
      formatting: left.formatting,
      propertyChanges: left.propertyChanges,
    }) ===
    canonicalJson({
      formatting: right.formatting,
      propertyChanges: right.propertyChanges,
    })
  );
}

/**
 * The authored `w:r` this leaf came from, when it names one.
 *
 * Two leaves that share an id are two pieces of one authored run — the cut a
 * page-break atom makes — and the save leg rejoins them. Two leaves with
 * different ids are two runs however alike their formatting, which is what
 * keeps both sides' `w:rsid*` alive across a paragraph the editor rebuilt.
 */
function runIdentityId(node: PMNode): number | undefined {
  const mark = node.marks.find(
    ({ type }) => type.name === RUN_IDENTITY_MARK_NAME,
  );
  return mark ? expectRunIdentityMarkAttrs(mark).id : undefined;
}

function canJoinOwnedRuns(
  previous: Run | undefined,
  run: Run,
  node: PMNode,
  sourceRunOwners: WeakMap<Run, number>,
): previous is Run {
  if (!previous || !runsShareProperties(previous, run)) {
    return false;
  }
  const ownerId = runIdentityId(node);
  return ownerId !== undefined && sourceRunOwners.get(previous) === ownerId;
}

function rememberSourceRunOwner(
  run: Run,
  node: PMNode,
  sourceRunOwners: WeakMap<Run, number>,
): void {
  const ownerId = runIdentityId(node);
  if (ownerId !== undefined) {
    sourceRunOwners.set(run, ownerId);
  }
}

function appendRunToTrackedWrapper(
  wrapper: TrackedRunWrapper,
  run: Run,
  node: PMNode,
  sourceRunOwners: WeakMap<Run, number>,
): void {
  const previous = wrapper.content.at(-1);
  if (
    previous?.type === "run" &&
    canJoinOwnedRuns(previous, run, node, sourceRunOwners)
  ) {
    previous.content.push(...run.content);
    return;
  }
  wrapper.content.push(run);
  rememberSourceRunOwner(run, node, sourceRunOwners);
}

function appendRunToHyperlink(
  hyperlink: Hyperlink,
  run: Run,
  node: PMNode,
  sourceRunOwners: WeakMap<Run, number>,
): void {
  const previous = hyperlink.children.at(-1);
  if (
    previous?.type === "run" &&
    canJoinOwnedRuns(previous, run, node, sourceRunOwners)
  ) {
    previous.content.push(...run.content);
    return;
  }
  hyperlink.children.push(run);
  rememberSourceRunOwner(run, node, sourceRunOwners);
}

type CreatePageBreakCarrierRunOptions = RunFormattingContext & {
  clear?: BreakContent["clear"];
  marks?: readonly Mark[];
};

function createPageBreakCarrierRun({
  baseParagraphFormatting,
  clear,
  inheritedFormatting,
  marks,
  styleResolver,
}: CreatePageBreakCarrierRunOptions): Run {
  const run: Run = {
    type: "run",
    content: [
      {
        type: "break",
        breakType: "page",
        ...(clear !== undefined ? { clear } : {}),
      },
    ],
  };
  const formatting = getAtomRunFormattingFromMarks(marks, {
    baseParagraphFormatting,
    inheritedFormatting,
    styleResolver,
  });
  if (formatting) {
    run.formatting = formatting;
  }
  if (marks) {
    restoreRunRecord(run, marks);
  }
  return run;
}

/**
 * Create a Run containing a line break
 */
function createBreakRun(
  attrs: HardBreakAttrs,
  marks?: readonly Mark[],
  formattingContext?: MarksToTextFormattingOptions,
): Run {
  const breakContent: BreakContent =
    attrs.sourceElement === "cr"
      ? { type: "break", sourceElement: "cr" }
      : {
          type: "break",
          ...(attrs.sourceElement !== undefined
            ? { sourceElement: attrs.sourceElement }
            : {}),
          ...(attrs.breakType !== undefined
            ? { breakType: attrs.breakType }
            : {}),
          ...(attrs.clear !== undefined ? { clear: attrs.clear } : {}),
        };

  const run: Run = {
    type: "run",
    content: [breakContent],
  };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  if (formatting) {
    run.formatting = formatting;
  }
  if (marks) {
    restoreRunRecord(run, marks);
  }
  return run;
}

function createRenderedPageBreakRun(): Run {
  return {
    type: "run",
    content: [{ type: "renderedPageBreak" }],
  };
}

/**
 * Create a Run containing a tab
 */
function createTabRun(
  node: PMNode,
  marks?: readonly Mark[],
  formattingContext?: MarksToTextFormattingOptions,
): Run {
  const { positional } = expectTabAttrs(node);
  const tabContent: TabContent = {
    type: "tab",
    ...(positional ? { positional } : {}),
  };

  const run: Run = {
    type: "run",
    content: [tabContent],
  };
  const formatting = getAtomRunFormattingFromMarks(marks, formattingContext);
  if (formatting) {
    run.formatting = formatting;
  }
  if (marks) {
    restoreRunRecord(run, marks);
  }
  return run;
}

/**
 * Create a SimpleField or ComplexField from a PM field node
 */
type CreateFieldFromNodeOptions = Partial<RunFormattingContext> & {
  marks?: readonly Mark[];
  textBoxAnchorMarkers?: Map<string, Run> | undefined;
};

const FIELD_WIDE_MARK_NAMES = new Set([
  "comment",
  "deletion",
  "insertion",
  "moveFrom",
  "moveTo",
]);

/**
 * A change or comment over a whole field marks its result as well; the field
 * as a whole is what writes them, so the result's runs do not repeat them.
 */
const withoutTheFieldsOwnMarks = (node: PMNode): PMNode => {
  if (node.marks.length === 0) return node;
  const children: PMNode[] = [];
  node.forEach((child) => {
    children.push(
      child.mark(
        child.marks.filter(
          (mark) =>
            !FIELD_WIDE_MARK_NAMES.has(mark.type.name) ||
            !mark.isInSet(node.marks),
        ),
      ),
    );
  });
  return recreateProseNodeWithParagraphPropertySource(node, {
    content: Fragment.fromArray(children),
  });
};

function createFieldFromNode(
  node: PMNode,
  {
    baseParagraphFormatting,
    inheritedFormatting,
    marks,
    styleResolver,
    textBoxAnchorMarkers,
  }: CreateFieldFromNodeOptions,
): SimpleField | ComplexField {
  const attrs = expectFieldAttrs(node);
  const formatting =
    marks && marks.length > 0
      ? marksToTextFormatting(marks, {
          baseParagraphFormatting,
          inheritedFormatting,
          styleResolver,
        })
      : undefined;
  const fieldFormattingContext = {
    baseParagraphFormatting,
    inheritedFormatting,
    styleResolver: styleResolver ?? null,
  };
  const extractedContent = extractParagraphContent(
    withoutTheFieldsOwnMarks(node),
    undefined,
    undefined,
    textBoxAnchorMarkers,
    false,
    fieldFormattingContext,
  ).filter(isSimpleFieldReadContent);
  // A result-less PAGE/NUMPAGES field gets its visible fallback from
  // `materializeSerializerFieldFallbacks`, before the walk reaches here, so a
  // read can opt out of it while a save keeps it.
  const displayText = attrs.displayText ?? "";

  const displayRun: Run = {
    type: "run",
    content: [{ type: "text" as const, text: displayText }],
    ...(formatting && Object.keys(formatting).length > 0 ? { formatting } : {}),
  };
  if (marks) {
    restoreRunRecord(displayRun, marks);
  }
  const fieldContent =
    extractedContent.length > 0
      ? synchronizeFieldDisplayText(extractedContent, displayText, displayRun)
      : [];
  const fallbackFieldContent = displayText
    ? [displayRun]
    : reconcileEmptyFieldResultRuns(attrs._docxEmptyResultRuns, displayRun);

  if (attrs.fieldKind === "complex") {
    const complex: ComplexField = {
      type: "complexField",
      instruction: attrs.instruction,
      fieldType: attrs.fieldType,
      fieldCode:
        attrs._docxFieldCode?.instruction === attrs.instruction
          ? attrs._docxFieldCode.runs
          : [],
      fieldResult:
        fieldContent.length > 0
          ? fieldContent.filter(
              (content): content is Run => content.type === "run",
            )
          : fallbackFieldContent,
    };
    if (attrs.fldLock !== undefined) {
      complex.fldLock = attrs.fldLock;
    }
    if (attrs.dirty !== undefined) {
      complex.dirty = attrs.dirty;
    }
    if (attrs.fieldResultIsFallback !== undefined) {
      complex.fieldResultIsFallback = attrs.fieldResultIsFallback;
    }
    if (attrs.formFieldDataXml !== undefined) {
      complex.formFieldDataXml = attrs.formFieldDataXml;
    }
    if (attrs.numberingChangeXml !== undefined) {
      complex.numberingChangeXml = attrs.numberingChangeXml;
    }
    return complex;
  }

  const simple: SimpleField = {
    type: "simpleField",
    instruction: attrs.instruction,
    fieldType: attrs.fieldType,
    content: fieldContent.length > 0 ? fieldContent : fallbackFieldContent,
  };
  if (attrs.fldLock !== undefined) {
    simple.fldLock = attrs.fldLock;
  }
  if (attrs.dirty !== undefined) {
    simple.dirty = attrs.dirty;
  }
  return simple;
}

const reconcileEmptyFieldResultRuns = (
  runs: readonly Run[] | undefined,
  displayRun: Run,
): Run[] => {
  if (!runs?.length) return [];

  // convertField projects the first stated formatting and every empty result
  // revision to marks; retain each revision on its authored run on save.
  const firstFormatting = runs.findIndex((run) => run.formatting !== undefined);
  const formattingOwner = firstFormatting < 0 ? 0 : firstFormatting;
  const projectedChanges = displayRun.propertyChanges ?? [];
  const projectedById = new Map<number, number[]>();
  projectedChanges.forEach((change, index) => {
    const positions = projectedById.get(change.info.id) ?? [];
    positions.push(index);
    projectedById.set(change.info.id, positions);
  });
  const usedChanges = new Set<number>();
  const reconciled = runs.map((run, index) => {
    const propertyChanges = run.propertyChanges?.flatMap((change) => {
      const projectedIndex = projectedById.get(change.info.id)?.shift();
      if (projectedIndex === undefined) return [];
      usedChanges.add(projectedIndex);
      const projected = projectedChanges[projectedIndex];
      return projected ? [projected] : [];
    });
    if (index !== formattingOwner && !run.propertyChanges && index !== 0)
      return run;

    let formatting =
      index === formattingOwner ? displayRun.formatting : run.formatting;
    if (
      index === formattingOwner &&
      !formatting &&
      run.formatting &&
      Object.keys(run.formatting).length === 0
    ) {
      formatting = run.formatting;
    }
    const preservedAttributes =
      index === 0
        ? (displayRun.preservedAttributes ?? run.preservedAttributes)
        : run.preservedAttributes;
    const current: Run = {
      type: "run",
      content: run.content,
      ...(formatting ? { formatting } : {}),
      ...(propertyChanges?.length ? { propertyChanges } : {}),
      ...(preservedAttributes ? { preservedAttributes } : {}),
    };
    return current;
  });
  const newChanges = projectedChanges.filter(
    (_, index) => !usedChanges.has(index),
  );
  if (newChanges.length > 0) {
    const first = reconciled[0];
    if (first) {
      reconciled[0] = {
        ...first,
        propertyChanges: [...(first.propertyChanges ?? []), ...newChanges],
      };
    }
  }
  return reconciled;
};

/**
 * A result without its hyphen elements, and without a run that held nothing
 * else. They are part of the text a new display text replaces.
 */
const withoutHyphenElements = <Item extends ParagraphContent>(
  items: Item[],
): Item[] =>
  items.filter((item) => {
    switch (item.type) {
      case "run": {
        const kept = item.content.filter(
          ({ type }) => type !== "softHyphen" && type !== "noBreakHyphen",
        );
        if (kept.length === item.content.length) {
          return true;
        }
        item.content = kept;
        return kept.length > 0;
      }
      case "hyperlink":
        item.children = withoutHyphenElements(item.children);
        return true;
      case "inlineWrapper":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        item.content = withoutHyphenElements(item.content);
        return true;
      default:
        return true;
    }
  });

const synchronizeFieldDisplayText = (
  fieldContent: SimpleField["content"],
  displayText: string,
  fallbackRun: Run,
): SimpleField["content"] => {
  const currentText = getFindParagraphText({
    type: "paragraph",
    content: fieldContent,
  });
  if (currentText === displayText) {
    return fieldContent;
  }
  const content = withoutHyphenElements(fieldContent);
  // A transparent wrapper is stepped through rather than stopped at: the runs
  // it holds carry the field's cached display, so a field whose result was
  // authored inside a `w:bdo` must not read as holding no text at all.
  const visitRunsIn = (
    items: readonly ParagraphContent[],
    visit: (run: Run) => void,
  ): void => {
    for (const child of items) {
      if (child.type === "run") {
        visit(child);
        continue;
      }
      if (
        child.type === "hyperlink" ||
        child.type === "inlineWrapper" ||
        child.type === "insertion" ||
        child.type === "deletion" ||
        child.type === "moveFrom" ||
        child.type === "moveTo"
      ) {
        visitRunsIn(
          child.type === "hyperlink" ? child.children : child.content,
          visit,
        );
      }
    }
  };
  const visitRuns = (visit: (run: Run) => void): void => {
    visitRunsIn(content, visit);
  };
  let replacedText = false;
  visitRuns((run) => {
    for (const runContent of run.content) {
      if (runContent.type !== "text") {
        continue;
      }
      runContent.text = replacedText ? "" : displayText;
      replacedText = true;
    }
  });
  if (replacedText) {
    return content;
  }

  const hyperlink = content.find((child) => child.type === "hyperlink");
  if (!hyperlink) {
    content.push(fallbackRun);
    return content;
  }
  const firstEnd = hyperlink.children.findIndex(
    (child) => child.type === "bookmarkEnd",
  );
  hyperlink.children.splice(
    firstEnd < 0 ? hyperlink.children.length : firstEnd,
    0,
    fallbackRun,
  );
  return content;
};

/**
 * Create a MathEquation from a PM math node
 */
function createMathFromNode(node: PMNode): MathEquation {
  const attrs = expectMathAttrs(node);

  const math: MathEquation = {
    type: "mathEquation",
    display: attrs.display ?? "inline",
    ommlXml: attrs.ommlXml,
  };
  if (attrs.plainText) {
    math.plainText = attrs.plainText;
  }
  return math;
}

/**
 * A revision that encloses a control, written around the control.
 *
 * `w:ins > w:sdt` and `w:sdt > w:ins` reach the editor as the same revision
 * mark on the same leaves; the control's enclosing-revision record says which
 * one it was (`contentControlRevisions.ts`). A revision it names that still
 * covers every child goes outermost, the only form in which accepting or
 * rejecting the change is an operation over the whole control: the reader who
 * inserted a bound field inserted the field, not its text.
 *
 * Any other revision, including one over all of the content, revises the
 * content and stays where the editor holds it, per child.
 */
const hoistUniformRevision = (
  sdt: InlineSdt,
  enclosingIds: readonly number[],
): InlineSdt | TrackedRunWrapper => {
  const only = sdt.content.length === 1 ? sdt.content.at(0) : undefined;
  if (
    only === undefined ||
    !isRevisionWrapper(only) ||
    !enclosingIds.includes(only.info.id)
  ) {
    return sdt;
  }
  // The two wrappers decide admission separately, so a revision may hold
  // content the control does not: moving that inside the control would write
  // markup the control's content model rejects. Nothing is hoisted in that
  // case, and the revision stays where the editor holds it.
  const admitted = only.content.filter(isInlineSdtContent);
  if (admitted.length !== only.content.length) {
    return sdt;
  }
  return { ...only, content: [{ ...sdt, content: admitted }] };
};

/**
 * Create an InlineSdt from a PM sdt node
 */
type CreateInlineSdtFromNodeOptions = {
  node: PMNode;
  paragraphOffsetBase: number;
  lastOffsetByCommentId: ReadonlyMap<number, number>;
  textBoxAnchorMarkers?: Map<string, Run>;
  formattingContext?: RunFormattingContext;
  openedBefore: ReadonlySet<number>;
  openedAfter: ReadonlySet<number>;
};

function createInlineSdtFromNode({
  node,
  paragraphOffsetBase,
  lastOffsetByCommentId,
  textBoxAnchorMarkers,
  formattingContext,
  openedBefore,
  openedAfter,
}: CreateInlineSdtFromNodeOptions): InlineSdt | TrackedRunWrapper {
  const attrs = expectSdtAttrs(node);
  const properties = sdtPropertiesFromAttrs(attrs);

  // The control keeps everything `CT_SdtContentRun` admits, so docProps-bound
  // fields, reviewed template content and markup folio does not model all
  // survive the round trip. What it admits is `INLINE_SDT_CONTENT`, bound to
  // the content type itself, so this cannot drift from the model, from the
  // parser, or from `serializeInlineSdt`.
  const content = extractParagraphContent(
    node,
    undefined,
    undefined,
    textBoxAnchorMarkers,
    false,
    formattingContext,
    node.childCount === 0
      ? undefined
      : {
          openedBefore,
          openedAfter,
          paragraphOffsetBase,
          lastOffsetByCommentId,
        },
  ).filter(isInlineSdtContent);

  return hoistUniformRevision(
    {
      type: "inlineSdt",
      properties,
      content,
    },
    enclosingRevisionIds(node),
  );
}

/**
 * Create a Run containing an image
 */
/**
 * Restore the `w:rPr` an inline atom carried from its source run.
 *
 * Image and shape nodes do not hold the run's formatting marks
 * (`withRunBoundaryMarks` in toProseDoc keeps them off), so the run rebuilt
 * around one has no other record of the properties it was authored with.
 */
const carriedRunFormatting = (
  formatting: TextFormatting | undefined,
): Pick<Run, "formatting"> | Record<string, never> =>
  formatting && Object.keys(formatting).length > 0 ? { formatting } : {};

/**
 * The anchor record off a node's attrs, copied so the model never aliases a
 * ProseMirror attribute object.
 */
const restoredDrawingAnchor = (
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

function createImageRun(node: PMNode): Run {
  const attrs = expectImageAttrs(node);

  // Determine wrap type from attrs (default: inline)
  const wrapType = attrs.wrapType || "inline";

  const wrap: ImageWrap = { type: wrapType };
  assignWrapDistances(wrap, attrs);

  // Restore wrapText from PM attr
  if (attrs.wrapText) {
    wrap.wrapText = attrs.wrapText;
  }

  const authoredEmu = attrs._docxAuthoredEmu;
  // The attr is an unvalidated string, and a node projected from a drawing
  // that carries no relationship holds nothing or holds `""`; both are the
  // same fact, and the model has one spelling for it.
  const rId = relationshipIdOf(attrs.rId);
  const image: Image = {
    type: "image",
    ...(rId === undefined ? {} : { rId }),
    src: attrs.src,
    size: {
      width: emuFromPixels(attrs.width || 0, "width", authoredEmu, emuToPixels),
      height: emuFromPixels(
        attrs.height || 0,
        "height",
        authoredEmu,
        emuToPixels,
      ),
    },
    wrap,
  };
  if (attrs.pictureNames != null) {
    image.pictureNames = { ...attrs.pictureNames };
  }
  if (attrs.docPrName != null) {
    image.docPrName = attrs.docPrName;
  }
  if (attrs.alt != null) {
    image.alt = attrs.alt;
  }
  if (attrs.title != null) {
    image.title = attrs.title;
  }

  const imageTransform = readAuthoredTransform(attrs);
  if (imageTransform) {
    image.transform = imageTransform;
  }

  // eigenpal #424 (opacity render pipeline). PM schema default is `null`;
  // use `!= null` so the model only carries an explicit opacity value.
  if (attrs.opacity != null) {
    image.opacity = attrs.opacity;
  }

  if (attrs.brightness != null || attrs.contrast != null) {
    image.effects = {
      ...(attrs.brightness == null ? {} : { brightness: attrs.brightness }),
      ...(attrs.contrast == null ? {} : { contrast: attrs.contrast }),
    };
  }

  const imagePosition = imagePositionFromAttrs(attrs.position);
  if (imagePosition) {
    image.position = imagePosition;
  }
  const imageAnchor = restoredDrawingAnchor(attrs.anchor);
  if (imageAnchor) {
    image.anchor = imageAnchor;
  }
  if (attrs.decorative !== undefined) {
    image.decorative = attrs.decorative;
  }
  if (attrs.hidden !== undefined) {
    image.hidden = attrs.hidden;
  }
  if (attrs.docPrExtensions !== undefined) {
    // Copy, so the model never aliases the PM attr array.
    image.docPrExtensions = [...attrs.docPrExtensions];
  }
  if (attrs.frameLocks !== undefined) {
    // Copy, so the model never aliases the PM attr object.
    image.frameLocks = { ...attrs.frameLocks };
  }

  // Round-trip border/outline
  if (attrs.borderWidth && attrs.borderWidth > 0) {
    const outline: ShapeOutline = {
      width: emuFromPixels(
        attrs.borderWidth,
        "borderWidth",
        authoredEmu,
        emuToStrokePixels,
      ),
      dash: presetDashForCssBorderStyle(attrs.borderStyle),
    };
    if (attrs.borderColor) {
      outline.color = { rgb: attrs.borderColor.replace("#", "") };
    }
    image.outline = outline;
  }

  // Round-trip image hyperlink
  if (attrs.hlinkHref) {
    image.hlinkHref = attrs.hlinkHref;
  }
  if (attrs.docPrId !== undefined) {
    image.id = attrs.docPrId;
  }
  if (attrs.hlinkClickSource !== undefined) {
    image.hlinkClickSource = { ...attrs.hlinkClickSource };
  }
  if (attrs.hlinkHoverXml !== undefined) {
    image.hlinkHoverXml = attrs.hlinkHoverXml;
  }
  if (attrs.hlinkRId) {
    image.hlinkRId = attrs.hlinkRId;
  }

  // eigenpal #424: fold crop fractions back into Image.crop. PM defaults are
  // `null`, so `!= null` catches both null and undefined; zero sides are
  // omitted to keep the serialized <a:srcRect/> terse.
  const cropTop =
    attrs.cropTop != null && attrs.cropTop > 0 ? attrs.cropTop : undefined;
  const cropRight =
    attrs.cropRight != null && attrs.cropRight > 0
      ? attrs.cropRight
      : undefined;
  const cropBottom =
    attrs.cropBottom != null && attrs.cropBottom > 0
      ? attrs.cropBottom
      : undefined;
  const cropLeft =
    attrs.cropLeft != null && attrs.cropLeft > 0 ? attrs.cropLeft : undefined;
  if (
    cropTop !== undefined ||
    cropRight !== undefined ||
    cropBottom !== undefined ||
    cropLeft !== undefined
  ) {
    const crop: NonNullable<Image["crop"]> = {};
    if (cropTop !== undefined) {
      crop.top = cropTop;
    }
    if (cropRight !== undefined) {
      crop.right = cropRight;
    }
    if (cropBottom !== undefined) {
      crop.bottom = cropBottom;
    }
    if (cropLeft !== undefined) {
      crop.left = cropLeft;
    }
    image.crop = crop;
  }

  // Fold wp:effectExtent back into Image.padding. Unlike crop, a zero side is
  // kept: the parser only produces padding when some side is non-zero, and it
  // then records all four, so dropping zeros would reshape the parsed model.
  const { paddingTop, paddingRight, paddingBottom, paddingLeft } = attrs;
  if (
    paddingTop !== undefined ||
    paddingRight !== undefined ||
    paddingBottom !== undefined ||
    paddingLeft !== undefined
  ) {
    const padding: NonNullable<Image["padding"]> = {};
    if (paddingTop !== undefined) {
      padding.top = paddingTop;
    }
    if (paddingRight !== undefined) {
      padding.right = paddingRight;
    }
    if (paddingBottom !== undefined) {
      padding.bottom = paddingBottom;
    }
    if (paddingLeft !== undefined) {
      padding.left = paddingLeft;
    }
    image.padding = padding;
  }

  const run: Run = {
    type: "run",
    ...carriedRunFormatting(attrs._docxRunFormatting),
    content: [drawingFromImageAttrs(image, attrs)],
  };
  restoreRunRecord(run, node.marks);
  return run;
}

/**
 * Rebuild the `DrawingContent` union member the image node came from.
 *
 * Each branch is listed in full rather than spread over a base object, so a
 * field from one mode cannot leak into another.
 */
const drawingFromImageAttrs = (
  image: Image,
  attrs: ImageAttrs,
): DrawingContent => {
  const mode = attrs._docxRawXmlMode;
  switch (mode) {
    case undefined:
      return {
        type: "drawing",
        image,
        ...(attrs._docxRawXml ? { rawXml: attrs._docxRawXml } : {}),
        ...(attrs._docxRawXml
          ? { rawImageFingerprint: imageRawXmlFingerprint(image) }
          : {}),
      };
    case DRAWING_RAW_XML_MODES.PRESERVE_ONLY:
      return {
        type: "drawing",
        image,
        rawXml:
          attrs._docxRawXml ??
          panic(
            "Preservation-only ProseMirror image attrs must include raw XML.",
          ),
        rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
      };
    case DRAWING_RAW_XML_MODES.PREVIEW_ONLY:
      // `mergeImageAttrs` drops the capture marker when an edit reaches a
      // preview, so its absence — not its value — reports the edit. The
      // captured value cannot be compared against the image rebuilt here: the
      // projection is lossy (EMU→px→EMU rounding alone shifts the size), so a
      // round-trip that changed nothing would look edited.
      return {
        type: "drawing",
        image,
        rawXml:
          attrs._docxRawXml ??
          panic("Preview-only ProseMirror image attrs must include raw XML."),
        rawImageFingerprint:
          attrs._docxRawImageFingerprint === undefined
            ? EDITED_PREVIEW_FINGERPRINT
            : imageRawXmlFingerprint(image),
        rawXmlMode: DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
        ...(attrs._docxLiftedTextBoxes === undefined
          ? {}
          : {
              liftedTextBoxes: copyLiftedTextBoxes(attrs._docxLiftedTextBoxes),
            }),
      };
    default:
      return mode satisfies never;
  }
};

/**
 * The shape a node rebuilds, with the `mc:AlternateContent` it was read from
 * while the node is unedited. The capture is re-fingerprinted against the
 * rebuilt shape, which the lossy projection makes differ from the parsed one.
 */
type ShapeContentFromNodeOptions = {
  node: PMNode;
  shape: Shape;
  captured: AlternateContentAttrs | undefined;
};

const shapeContentFromNode = ({
  node,
  shape,
  captured,
}: ShapeContentFromNodeOptions): ShapeContent => {
  const xml = unchangedAlternateContentXml(node, captured);
  if (xml !== undefined) {
    return {
      type: "shape",
      shape,
      alternateContent: refingerprintShapeAlternateContent(shape, xml),
    };
  }
  const editedCapture = editedAlternateContent(node, captured);
  return editedCapture?.shapeFingerprint === undefined ||
    editedCapture.structureFingerprint === undefined
    ? { type: "shape", shape }
    : {
        type: "shape",
        shape,
        alternateContent: {
          verbatimXml: editedCapture.xml,
          verbatimFingerprint: editedCapture.shapeFingerprint,
          verbatimStructureFingerprint: editedCapture.structureFingerprint,
        },
      };
};

/**
 * Create a Run from a ProseMirror shape node
 */
function createShapeRun(node: PMNode): Run {
  const attrs = expectShapeAttrs(node);

  const authoredEmu = attrs._docxAuthoredEmu;
  const shape: Shape = {
    type: "shape",
    shapeType: (attrs.shapeType || "rect") as Shape["shapeType"],
    size: {
      width: attrs.width
        ? emuFromPixels(attrs.width, "width", authoredEmu, emuToPixels)
        : 0,
      height: attrs.height
        ? emuFromPixels(attrs.height, "height", authoredEmu, emuToPixels)
        : 0,
    },
  };
  if (attrs.shapeId) {
    shape.id = attrs.shapeId;
  }
  // `""` is a name someone wrote, so presence is the test, not truthiness.
  if (attrs.shapeName !== undefined) {
    shape.name = attrs.shapeName;
  }
  if (attrs.alt !== undefined) {
    shape.alt = attrs.alt;
  }
  if (attrs.title !== undefined) {
    shape.title = attrs.title;
  }
  const geometryAdjustments = parseShapeGeometryAdjustments(
    attrs.geometryAdjustments,
  );
  if (geometryAdjustments !== undefined) {
    shape.geometryAdjustments = geometryAdjustments;
  }
  const shapeTransform = readAuthoredTransform(attrs);
  if (shapeTransform) {
    shape.transform = shapeTransform;
  }

  const wrap: ImageWrap = { type: attrs.wrapType || "inline" };
  assignWrapDistances(wrap, attrs);
  if (attrs.wrapText) {
    wrap.wrapText = attrs.wrapText;
  }
  shape.wrap = wrap;

  const shapePosition = imagePositionFromAttrs(attrs.position);
  if (shapePosition) {
    shape.position = shapePosition;
  }
  const shapeAnchor = restoredDrawingAnchor(attrs.anchor);
  if (shapeAnchor) {
    shape.anchor = shapeAnchor;
  }

  // Fill
  if (attrs.fillType === "gradient" && attrs.gradientStops) {
    // Round-trip gradient fill
    try {
      const parsed = JSON.parse(attrs.gradientStops) as {
        position: number;
        color: string;
      }[];
      const gradient: NonNullable<ShapeFill["gradient"]> = {
        type: (attrs.gradientType || "linear") as
          "linear" | "radial" | "rectangular" | "path",
        stops: parsed.map((s) => ({
          position: s.position,
          color: { rgb: s.color.replace("#", "") },
        })),
      };
      if (attrs.gradientAngle) {
        gradient.angle = attrs.gradientAngle;
      }
      shape.fill = { type: "gradient", gradient };
    } catch {
      shape.fill = {
        type: "solid",
        color: { rgb: (attrs.fillColor || "000000").replace("#", "") },
      };
    }
  } else if (attrs.fillColor) {
    shape.fill = {
      type: attrs.fillType ?? "solid",
      color: attrs.fillColorValue ?? { rgb: attrs.fillColor.replace("#", "") },
    };
  } else if (attrs.fillType === "none") {
    shape.fill = { type: "none" };
  }

  // Outline. `outlineStyle === "none"` is the explicit "no outline" sentinel
  // (see OUTLINE_STYLE_ATTR_VALUES): suppress the `<a:ln>` element entirely so a
  // border-free shape round-trips border-free, even if other outline attrs (a
  // leftover colour/width) linger on the node.
  if (
    attrs.outlineStyle !== "none" &&
    ((attrs.outlineWidth !== undefined && attrs.outlineWidth > 0) ||
      attrs.outlineColor ||
      attrs.outlineStyle ||
      attrs.outlineCap ||
      attrs.outlineJoin ||
      attrs.outlineHeadEnd ||
      attrs.outlineTailEnd)
  ) {
    const shapeOutline: ShapeOutline = {};
    if (attrs.outlineWidth !== undefined && attrs.outlineWidth > 0) {
      shapeOutline.width = emuFromPixels(
        attrs.outlineWidth,
        "outlineWidth",
        authoredEmu,
        emuToStrokePixels,
      );
    }
    if (attrs.outlineStyle) {
      const dash = normalizeShapeOutlineDash(attrs.outlineStyle);
      if (dash !== undefined) {
        shapeOutline.dash = dash;
      }
    }
    if (attrs.outlineCap) {
      shapeOutline.cap = attrs.outlineCap;
    }
    if (attrs.outlineJoin) {
      shapeOutline.join = attrs.outlineJoin;
    }
    if (attrs.outlineHeadEnd) {
      shapeOutline.headEnd = attrs.outlineHeadEnd;
    }
    if (attrs.outlineTailEnd) {
      shapeOutline.tailEnd = attrs.outlineTailEnd;
    }
    if (attrs.outlineColor) {
      shapeOutline.color = attrs.outlineColorValue ?? {
        rgb: attrs.outlineColor.replace("#", ""),
      };
    }
    shape.outline = shapeOutline;
  }

  const shapeContent = shapeContentFromNode({
    node,
    shape,
    captured: attrs._docxAlternateContent,
  });

  const run: Run = {
    type: "run",
    ...carriedRunFormatting(attrs._docxRunFormatting),
    content: [shapeContent],
  };
  restoreRunRecord(run, node.marks);
  return run;
}

// ============================================================================
// TABLE CONVERSION
// ============================================================================

/**
 * Convert a ProseMirror table node to our Table type
 */
/**
 * A table the editor created carries no `w:tblPr`, so the borders its cells
 * were built with are the only record of what the table looks like. Lift the
 * first bordered cell's set to the table.
 *
 * Only for such a table: a table read from a package states its own
 * `w:tblBorders` or deliberately states none, and its cells' borders may be
 * the table style's rather than their own. Inferring there invents a
 * `w:tblBorders` the source never had, and it outranks the table style on
 * reload (`formatting.borders: absent became object` in the corpus census).
 */
function inferTableBorders(rows: TableRow[]): TableBorders | undefined {
  for (const row of rows) {
    for (const cell of row.cells) {
      const borders = cell.formatting?.borders;
      if (borders) {
        const base =
          borders.top ||
          borders.left ||
          borders.right ||
          borders.bottom ||
          borders.insideH ||
          borders.insideV;
        if (!base) {
          return undefined;
        }
        return {
          top: borders.top ?? base,
          bottom: borders.bottom ?? base,
          left: borders.left ?? base,
          right: borders.right ?? base,
          insideH: borders.insideH ?? borders.bottom ?? base,
          insideV: borders.insideV ?? borders.right ?? base,
        };
      }
    }
  }
  return undefined;
}

function convertPMTable(
  node: PMNode,
  documentCounts?: TrackedChangeCounts,
  styleResolver: StyleEngine | null = null,
): Table {
  const attrs = expectTableAttrs(node);
  const rows = convertPMTableRows(node, documentCounts, styleResolver);

  const formatting = tableAttrsToFormatting(attrs) || undefined;
  if (!formatting?.borders && !attrs._originalFormatting) {
    const inferredBorders = inferTableBorders(rows);
    if (inferredBorders) {
      if (formatting) {
        formatting.borders = inferredBorders;
      } else {
        // No other formatting — create a minimal formatting object with borders
        // so borders persist on round-trip.
        const minTable: Table = {
          type: "table",
          formatting: { borders: inferredBorders },
          rows,
        };
        if (attrs.columnWidths) {
          minTable.columnWidths = attrs.columnWidths;
        }
        restoreCarriedTableAttrs(minTable, attrs);
        return minTable;
      }
    }
  }

  const table: Table = { type: "table", rows };
  if (attrs.columnWidths) {
    table.columnWidths = attrs.columnWidths;
  }
  // An empty `w:tblPr` says nothing, and a table imported without one carries
  // `_originalFormatting` as an empty record to mark it as imported, so the
  // model must not gain a formatting object the document never had.
  if (formatting && Object.keys(formatting).length > 0) {
    table.formatting = formatting;
  }
  restoreCarriedTableAttrs(table, attrs);
  return table;
}

/**
 * Restore what PM carried opaquely on the table attrs, on both paths out of
 * {@link convertPMTable}.
 *
 * `w:tblPrChange` (same rationale as the paragraph `_propertyChanges` attr)
 * must survive an edit so the saved DOCX keeps the tracked property-change
 * history, and the child sink must survive it so the markup the table held
 * beside its rows comes back between the same two.
 */
function restoreCarriedTableAttrs(table: Table, attrs: TableAttrs): void {
  const widths = table.columnWidths;
  const omitted = attrs._omittedColumnWidths;
  if (
    widths !== undefined &&
    omitted?.columnCount === widths.length &&
    Array.isArray(omitted.indices)
  ) {
    const indices = [
      ...new Set(
        omitted.indices.filter(
          (index) =>
            typeof index === "number" &&
            Number.isInteger(index) &&
            widths[index] === 0,
        ),
      ),
    ].sort((left, right) => left - right);
    if (indices.length > 0) table.omittedColumnWidthIndices = indices;
  }
  if (Array.isArray(attrs.tblPrChange) && attrs.tblPrChange.length > 0) {
    table.propertyChanges = [...attrs.tblPrChange];
  }
  // The markers the `w:tbl` held beside its rows, by reference so a table the
  // editor copied does not claim them too.
  if (attrs._bookmarks && attrs._bookmarks.length > 0) {
    table.bookmarks = attrs._bookmarks;
  }
  // The sink is carried by reference, so it is assigned as it arrived:
  // `keepOneRecordCarriedByIdentity` is what decides which table keeps it.
  if (hasSinkChildren(attrs._preserved)) {
    table.preserved = attrs._preserved;
  }
  if (attrs.carrierStack?.length) table.carrierStack = attrs.carrierStack;
}

function convertPMTableRows(
  node: PMNode,
  documentCounts?: TrackedChangeCounts,
  styleResolver: StyleEngine | null = null,
): TableRow[] {
  const cells = tableRowCells(node);
  const continuations: ContinuationCells = new Map();
  return node.children.map((rowNode, index) =>
    convertPMTableRow(rowNode, {
      rowCells: cells[index] ?? [],
      continuations,
      documentCounts,
      styleResolver,
    }),
  );
}

/**
 * Build CellMargins from PM margin attrs (top/bottom/left/right as number|null|undefined)
 */
function buildCellMarginsFromAttrs(m: {
  top?: number | null;
  bottom?: number | null;
  left?: number | null;
  right?: number | null;
}): CellMargins {
  const margins: CellMargins = {};
  if (m.top !== null && m.top !== undefined) {
    margins.top = { value: m.top, type: "dxa" };
  }
  if (m.bottom !== null && m.bottom !== undefined) {
    margins.bottom = { value: m.bottom, type: "dxa" };
  }
  if (m.left !== null && m.left !== undefined) {
    margins.left = { value: m.left, type: "dxa" };
  }
  if (m.right !== null && m.right !== undefined) {
    margins.right = { value: m.right, type: "dxa" };
  }
  return margins;
}

/**
 * Convert ProseMirror table attrs to TableFormatting
 */
/**
 * Whether a live attr still holds what the style cascade resolved to.
 *
 * `toProseDoc` seeds an attr with the EFFECTIVE value — a border a table
 * style supplied, a margin a table declared — because that is what the editor
 * renders with. A save must write only what the node itself states, or the
 * inherited value becomes a direct override that outranks the style it came
 * from on reload. The resolved companion is what tells the two apart.
 */
const sameResolvedValue = (live: unknown, resolved: unknown): boolean =>
  resolved !== undefined &&
  resolved !== null &&
  sameFormattingValue(live, resolved);

export function tableAttrsToFormatting(
  attrs: TableAttrs,
): TableFormatting | undefined {
  // ProseMirror uses null for an unset width. Materializing it as zero dxa
  // would prevent a property-change reject from restoring the original table.
  const tableWidth = attrs.width ?? undefined;
  const tableWidthType = attrs.widthType ?? undefined;
  // If we have the original formatting from the DOCX, use it as a base
  // for lossless round-trip. This preserves properties like cellSpacing,
  // indent, layout, bidi, overlap, shading that aren't tracked as PM attrs.
  if (attrs._originalFormatting) {
    const orig = attrs._originalFormatting;
    const result = { ...orig };

    // Override properties that user may have changed via editor commands
    if (attrs.styleId !== (orig.styleId ?? undefined)) {
      if (attrs.styleId) {
        result.styleId = attrs.styleId;
      } else {
        delete result.styleId;
      }
    }
    if (attrs.justification !== (orig.justification ?? undefined)) {
      if (attrs.justification) {
        result.justification = attrs.justification;
      } else {
        delete result.justification;
      }
    }
    if (attrs.floating !== (orig.floating ?? undefined)) {
      if (attrs.floating) {
        result.floating = attrs.floating;
      } else {
        delete result.floating;
      }
    }
    if (attrs.look !== (orig.look ?? undefined)) {
      if (attrs.look) {
        result.look = attrs.look;
      } else {
        delete result.look;
      }
    }
    // Borders: toProseDoc seeds attrs.borders with the same reference as
    // orig.borders, so a difference means a border command replaced them.
    if (attrs.borders !== (orig.borders ?? undefined)) {
      if (attrs.borders) {
        result.borders = attrs.borders;
      } else {
        delete result.borders;
      }
    }
    // Width: check if changed
    const origWidthVal = orig.width?.value;
    const origWidthType = orig.width?.type;
    if (tableWidth !== origWidthVal || tableWidthType !== origWidthType) {
      if (tableWidth !== undefined || tableWidthType !== undefined) {
        result.width = {
          value: tableWidth ?? 0,
          type: tableWidthType ?? "dxa",
        };
      } else {
        delete result.width;
      }
    }
    // Only what the table states: `cellMargins` also carries what the table
    // style resolved to, and writing that into `w:tblCellMar` would turn a
    // style's default into the table's own override.
    if (
      attrs.cellMargins &&
      !sameResolvedValue(attrs.cellMargins, attrs._resolvedCellMargins)
    ) {
      result.cellMargins = buildCellMarginsFromAttrs(attrs.cellMargins);
    }

    return result;
  }

  // Fallback: reconstruct formatting from individual attrs (e.g. for
  // newly created tables that don't have _originalFormatting)
  const hasFormatting =
    attrs.styleId ||
    tableWidth !== undefined ||
    tableWidthType !== undefined ||
    attrs.justification ||
    attrs.floating ||
    attrs.cellMargins ||
    attrs.look ||
    attrs.borders;

  if (!hasFormatting) {
    return undefined;
  }

  // Convert cellMargins back to CellMargins format (twips → TableMeasurement)
  const cellMargins = attrs.cellMargins
    ? buildCellMarginsFromAttrs(attrs.cellMargins)
    : undefined;

  // Restore width — handle width=0 with type="auto" (common OOXML pattern)
  let width: TableFormatting["width"];
  if (tableWidth !== undefined || tableWidthType !== undefined) {
    width = {
      value: tableWidth ?? 0,
      type: tableWidthType ?? "dxa",
    };
  }

  const f: TableFormatting = {};
  if (attrs.styleId) {
    f.styleId = attrs.styleId;
  }
  if (width) {
    f.width = width;
  }
  if (attrs.justification) {
    f.justification = attrs.justification;
  }
  if (attrs.floating) {
    f.floating = attrs.floating;
  }
  if (cellMargins) {
    f.cellMargins = cellMargins;
  }
  if (attrs.look) {
    f.look = attrs.look;
  }
  if (attrs.borders) {
    f.borders = attrs.borders;
  }
  return f;
}

/**
 * Convert a ProseMirror table row node to our TableRow type
 */
/** What the row states it omits follows what column edits made of it. */
const withOmittedGridSlots = (
  formatting: ReturnType<typeof tableRowAttrsToFormatting>,
  row: PMNode,
): ReturnType<typeof tableRowAttrsToFormatting> => {
  const statedBefore = formatting?.gridBefore ?? 0;
  const statedAfter = formatting?.gridAfter ?? 0;
  const { gridBefore, gridAfter } = rowGridOmissions(row, statedAfter);
  if (gridBefore === statedBefore && gridAfter === statedAfter) {
    return formatting;
  }
  const next = { ...formatting };
  if (gridBefore > 0) next.gridBefore = gridBefore;
  else delete next.gridBefore;
  if (gridAfter > 0) next.gridAfter = gridAfter;
  else delete next.gridAfter;
  return next;
};

type TableRowContext = {
  rowCells: readonly TableRowCell[];
  continuations: ContinuationCells;
  documentCounts: TrackedChangeCounts | undefined;
  styleResolver: StyleEngine | null;
};

function convertPMTableRow(
  node: PMNode,
  { rowCells, continuations, documentCounts, styleResolver }: TableRowContext,
): TableRow {
  const attrs = expectTableRowAttrs(node);
  const cells: TableCell[] = [];
  for (const cell of rowCells) {
    switch (cell.type) {
      case "own":
        cells.push(
          convertPMTableCell(cell.node, documentCounts, styleResolver),
        );
        break;
      case "continued":
        cells.push(continuedCell(cell, continuations));
        break;
      case "omitted": {
        // `w:gridBefore` and `w:gridAfter` describe absent grid positions,
        // not authored cells. The PM-only placeholder keeps TableMap
        // rectangular, while the row formatting carries the OOXML semantics.
        const placeholderIsEmpty =
          cell.node.childCount === 1 &&
          cell.node.child(0).type.name === "paragraph" &&
          cell.node.child(0).content.size === 0;
        if (!placeholderIsEmpty) {
          panic("An omitted table grid slot acquired authored content");
        }
        break;
      }
      default:
        cell satisfies never;
        panic("Unknown table row cell");
    }
  }

  const row: TableRow = { type: "tableRow", cells };
  const rowFormatting = withOmittedGridSlots(
    tableRowAttrsToFormatting(attrs),
    node,
  );
  if (rowFormatting) {
    row.formatting = rowFormatting;
  }
  // The table properties the row overrides, carried whole through PM.
  if (attrs._tablePropertyExceptions) {
    row.tablePropertyExceptions = attrs._tablePropertyExceptions;
  }
  if (Array.isArray(attrs.tblPrExChange) && attrs.tblPrExChange.length > 0) {
    row.tablePropertyExceptionChanges = [...attrs.tblPrExChange];
  }
  // Restore `w:trPrChange` entries PM carried opaquely (see the paragraph
  // `_propertyChanges` attr for the rationale).
  if (Array.isArray(attrs.trPrChange) && attrs.trPrChange.length > 0) {
    row.propertyChanges = [...attrs.trPrChange];
  }
  if (attrs._preservedAttributes && attrs._preservedAttributes.length > 0) {
    row.preservedAttributes = attrs._preservedAttributes;
  }
  if (attrs._bookmarks && attrs._bookmarks.length > 0) {
    row.bookmarks = attrs._bookmarks;
  }
  if (attrs._moveRangeMarkers?.length)
    row.moveRangeMarkers = attrs._moveRangeMarkers;
  if (attrs.contentControls && attrs.contentControls.length > 0) {
    row.contentControls = attrs.contentControls;
  }
  if (attrs.carrierStack?.length) row.carrierStack = attrs.carrierStack;
  if (hasSinkChildren(attrs._preserved)) {
    row.preserved = attrs._preserved;
  }
  if (attrs.trIns) {
    row.structuralChange = {
      type: "tableRowInsertion",
      info: {
        id: attrs.trIns.revisionId,
        author: attrs.trIns.author,
        ...(attrs.trIns.date != null && { date: attrs.trIns.date }),
        ...(attrs.trIns.utcDate != null && {
          utcDate: {
            attribute: DATE_UTC_ATTRIBUTE,
            value: attrs.trIns.utcDate,
          },
        }),
        ...(attrs.trIns.initials != null && { initials: attrs.trIns.initials }),
      },
    };
  } else if (attrs.trDel) {
    row.structuralChange = {
      type: "tableRowDeletion",
      info: {
        id: attrs.trDel.revisionId,
        author: attrs.trDel.author,
        ...(attrs.trDel.date != null && { date: attrs.trDel.date }),
        ...(attrs.trDel.utcDate != null && {
          utcDate: {
            attribute: DATE_UTC_ATTRIBUTE,
            value: attrs.trDel.utcDate,
          },
        }),
        ...(attrs.trDel.initials != null && { initials: attrs.trDel.initials }),
      },
    };
  }
  return row;
}

/** The continuation cells of each vertical merge of one table. */
type ContinuationCells = Map<VerticalMerge, readonly TableCell[]>;

/** The cell a merge continues into a row: the package's own, or a new one. */
function continuedCell(
  { merge, index }: Extract<TableRowCell, { type: "continued" }>,
  continuations: ContinuationCells,
): TableCell {
  let preserved = continuations.get(merge);
  if (preserved === undefined) {
    const payload = expectTableCellAttrs(
      merge.node,
    )._docxVMergeContinuationCells;
    preserved =
      payload === undefined || payload === null
        ? []
        : restoreTableCellsWithParagraphPropertySources(
            decodeTableCellParagraphSourcePayload(payload),
          );
    continuations.set(merge, preserved);
  }
  const cell = preserved[index];
  return cell
    ? continuationCellSpanning(cell, merge.colspan)
    : createVerticalMergeContinuationCell(merge.colspan);
}

/**
 * A continuation cell the package arrived with, spanning the columns its merge
 * spans NOW. The cell is carried whole for its `w:tcPr` and content, but a
 * column deleted or inserted through the merge changes the merge's width, and
 * a continuation still stating the old one leaves the row wider or narrower
 * than the grid and no longer under the cell it continues.
 */
function continuationCellSpanning(cell: TableCell, colspan: number): TableCell {
  const gridSpan = gridSpanInColumns(cell.formatting?.gridSpan);
  if (gridSpan === colspan) {
    return cell;
  }
  const { gridSpan: _staleSpan, ...formatting } = cell.formatting ?? {};
  return {
    ...cell,
    formatting: {
      ...formatting,
      vMerge: "continue",
      ...(colspan > 1 && { gridSpan: colspan }),
    },
  };
}

function createVerticalMergeContinuationCell(colspan: number): TableCell {
  const formatting: TableCellFormatting = { vMerge: "continue" };
  if (colspan > 1) {
    formatting.gridSpan = colspan;
  }
  return {
    type: "tableCell",
    content: [{ type: "paragraph", content: [] }],
    formatting,
  };
}

/**
 * Convert ProseMirror table row attrs to TableRowFormatting
 */
export function tableRowAttrsToFormatting(
  attrs: TableRowAttrs,
): TableRowFormatting | undefined {
  const liveHeader = attrs.isHeader === true;

  // If we have the original formatting from the DOCX, use it as a base
  // for lossless round-trip. This preserves properties like cantSplit,
  // justification, hidden, conditionalFormat that aren't tracked as PM attrs.
  if (attrs._originalFormatting) {
    const orig = attrs._originalFormatting;
    const result = { ...orig };

    // Override properties that user may have changed via editor commands
    if (attrs.height !== (orig.height?.value ?? undefined)) {
      if (attrs.height) {
        result.height = { value: attrs.height, type: "dxa" as const };
      } else {
        delete result.height;
      }
    }
    if (attrs.heightRule !== (orig.heightRule ?? undefined)) {
      if (attrs.heightRule) {
        result.heightRule = attrs.heightRule;
      } else {
        delete result.heightRule;
      }
    }
    const importedHeader = orig.header ?? attrs._resolvedHeader ?? false;
    if (liveHeader !== importedHeader) {
      if (liveHeader) {
        result.header = true;
      } else if (attrs._resolvedHeader === true) {
        result.header = false;
      } else {
        delete result.header;
      }
    }
    if (attrs.hidden !== orig.hidden) {
      if (attrs.hidden === undefined) {
        delete result.hidden;
      } else {
        result.hidden = attrs.hidden;
      }
    }

    return result;
  }

  // Fallback: reconstruct formatting from individual attrs
  const authoredHeader =
    liveHeader === (attrs._resolvedHeader === true) ? undefined : liveHeader;
  const hasFormatting =
    attrs.height || authoredHeader !== undefined || attrs.hidden !== undefined;

  if (!hasFormatting) {
    return undefined;
  }

  const f: TableRowFormatting = {};
  if (attrs.height) {
    f.height = { value: attrs.height, type: "dxa" };
  }
  if (attrs.heightRule) {
    f.heightRule = attrs.heightRule;
  }
  if (authoredHeader !== undefined) {
    f.header = authoredHeader;
  }
  if (attrs.hidden !== undefined) {
    f.hidden = attrs.hidden;
  }
  return f;
}

/**
 * Convert a ProseMirror table cell node to our TableCell type
 */
function convertPMTableCell(
  node: PMNode,
  documentCounts?: TrackedChangeCounts,
  styleResolver: StyleEngine | null = null,
): TableCell {
  const attrs = expectTableCellAttrs(node);
  const content: TableCellBlock[] = [];
  const textBoxAnchorMarkers = new Map<string, Run>();
  let previousStandaloneTextBox: PreviousStandaloneTextBox | null = null;

  // Extract cell content, including nested block controls.
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((contentNode) => {
    if (contentNode.type.name === "paragraph") {
      content.push(
        convertPMParagraph(
          contentNode,
          documentCounts,
          textBoxAnchorMarkers,
          styleResolver,
        ),
      );
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "table") {
      content.push(convertPMTable(contentNode, documentCounts, styleResolver));
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "blockSdt") {
      content.push(convertPMBlockSdt(contentNode, styleResolver));
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "blockCustomXml") {
      content.push(convertPMBlockCustomXml(contentNode, styleResolver));
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "textBox") {
      previousStandaloneTextBox = appendTextBoxBlock(content, contentNode, {
        pendingPageBreaks: 0,
        previousStandaloneTextBox,
        textBoxAnchorMarkers,
        styleResolver,
      });
    } else if (contentNode.type.name === "preservedBlock") {
      content.push({
        type: "preservedBlock",
        xml: expectPreservedBlockAttrs(contentNode).xml,
      });
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "blockBookmarkBoundary") {
      content.push(blockBookmarkMarker(contentNode));
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "blockMoveRangeBoundary") {
      content.push({ ...expectMoveRangeBoundaryAttrs(contentNode) });
      previousStandaloneTextBox = null;
    } else if (contentNode.type.name === "blockCommentRangeBoundary") {
      content.push({ ...expectCommentRangeBoundaryAttrs(contentNode).marker });
      previousStandaloneTextBox = null;
    }
  });

  removeUnresolvedTextBoxAnchors(content, textBoxAnchorMarkers);

  const cell: TableCell = { type: "tableCell", content };
  if (attrs._docxCellId !== undefined) {
    cell.id = attrs._docxCellId;
  }
  const cellFormatting = tableCellAttrsToFormatting(attrs);
  if (cellFormatting) {
    cell.formatting = cellFormatting;
  }
  // Restore `w:tcPrChange` entries PM carried opaquely (see the paragraph
  // `_propertyChanges` attr for the rationale).
  if (Array.isArray(attrs.tcPrChange) && attrs.tcPrChange.length > 0) {
    cell.propertyChanges = [...attrs.tcPrChange];
  }
  if (attrs.contentControls && attrs.contentControls.length > 0) {
    cell.contentControls = attrs.contentControls;
  }
  if (attrs.carrierStack?.length) cell.carrierStack = attrs.carrierStack;
  if (attrs.cellMarker) {
    const info = {
      id: attrs.cellMarker.info.revisionId,
      author: attrs.cellMarker.info.author,
      ...(attrs.cellMarker.info.date != null && {
        date: attrs.cellMarker.info.date,
      }),
      ...(attrs.cellMarker.info.utcDate != null && {
        utcDate: {
          attribute: DATE_UTC_ATTRIBUTE,
          value: attrs.cellMarker.info.utcDate,
        },
      }),
      ...(attrs.cellMarker.info.initials != null && {
        initials: attrs.cellMarker.info.initials,
      }),
    };
    if (attrs.cellMarker.kind === "merge") {
      cell.structuralChange = {
        type: "tableCellMerge",
        info,
        ...(attrs.cellMarker.verticalMerge !== undefined
          ? { verticalMerge: attrs.cellMarker.verticalMerge }
          : {}),
        ...(attrs.cellMarker.verticalMergeOriginal !== undefined
          ? { verticalMergeOriginal: attrs.cellMarker.verticalMergeOriginal }
          : {}),
      };
    } else {
      cell.structuralChange = {
        type:
          attrs.cellMarker.kind === "ins"
            ? "tableCellInsertion"
            : "tableCellDeletion",
        info,
      };
    }
  }
  return cell;
}

export const standaloneTableCellFromProseMirror = (node: PMNode): TableCell =>
  convertPMTableCell(node);

/** A table node's rows as the save writes them, vertical merges included. */
export const standaloneTableRowsFromProseMirror = (
  node: PMNode,
  styleResolver: StyleEngine | null = null,
): TableRow[] => convertPMTableRows(node, undefined, styleResolver);

/**
 * Convert ProseMirror table cell attrs to TableCellFormatting
 * Borders are stored as full BorderSpec objects — no conversion needed.
 */
type CellShading = NonNullable<TableCellFormatting["shading"]>;

const cellShadingFromAttrs = (attrs: TableCellAttrs): CellShading =>
  attrs.backgroundColor
    ? { fill: { rgb: attrs.backgroundColor } }
    : { pattern: "nil" };

export function tableCellAttrsToFormatting(
  attrs: TableCellAttrs,
): TableCellFormatting | undefined {
  const backgroundChanged =
    attrs.backgroundColor !== attrs._resolvedBackgroundColor;

  // If we have the original formatting from the DOCX, use it as a base
  // for lossless round-trip. This preserves properties like vMerge, fitText,
  // hideMark, conditionalFormat that aren't tracked as PM attrs.
  if (attrs._originalFormatting) {
    const orig = attrs._originalFormatting;
    const result = { ...orig };

    // Override properties that user may have changed via editor commands
    if (attrs.colspan > 1) {
      result.gridSpan = attrs.colspan;
    } else {
      delete result.gridSpan;
    }
    if (attrs.rowspan > 1) {
      result.vMerge = "restart";
    } else if (result.vMerge === "restart" && !attrs._preserveVMergeRestart) {
      delete result.vMerge;
    }
    // Only what the cell states: `attrs.width` also carries the width the
    // table resolved from its grid, and a merge clears an unsafe preferred
    // width, so neither `_originalFormatting.width` nor the rendered width may
    // decide whether a `w:tcW` goes back.
    const authoredWidth = attrs._authoredWidth;
    if (authoredWidth) {
      result.width = authoredWidth;
    } else {
      delete result.width;
    }
    // Only what the cell states: `verticalAlign` also carries what the table
    // style resolved to, which `_resolvedVerticalAlign` records.
    const verticalAlignBaseline =
      attrs._resolvedVerticalAlign ?? orig.verticalAlign ?? undefined;
    if ((attrs.verticalAlign ?? undefined) !== verticalAlignBaseline) {
      if (attrs.verticalAlign) {
        result.verticalAlign = attrs.verticalAlign;
      } else {
        delete result.verticalAlign;
      }
    }
    if (backgroundChanged) {
      result.shading = cellShadingFromAttrs(attrs);
    }
    // Only what the cell states: both attrs also carry what the table and the
    // table style resolved to, and writing those into `w:tcPr` would turn an
    // inherited value into the cell's own override.
    if (
      attrs.borders &&
      !sameResolvedValue(attrs.borders, attrs._resolvedBorders)
    ) {
      // The saved cell owns its borders; the attrs share them with the
      // editor state and the table style.
      result.borders = writableCopy<
        NonNullable<TableCellFormatting["borders"]>
      >(attrs.borders);
    }
    if (
      attrs.margins &&
      !sameResolvedValue(attrs.margins, attrs._resolvedMargins)
    ) {
      result.margins = buildCellMarginsFromAttrs(attrs.margins);
    }
    if (attrs.textDirection !== (orig.textDirection ?? undefined)) {
      if (attrs.textDirection) {
        result.textDirection = attrs.textDirection;
      } else {
        delete result.textDirection;
      }
    }
    // Off is the default, so a cell that stops wrapping states it and one that
    // wraps again drops the element.
    if (attrs.noWrap !== (orig.noWrap ?? undefined)) {
      if (attrs.noWrap === true) {
        result.noWrap = true;
      } else {
        delete result.noWrap;
      }
    }

    return Object.keys(result).length > 0 ? result : undefined;
  }

  // Fallback: reconstruct formatting from individual attrs
  const authoredWidth = attrs._authoredWidth;
  const hasFormatting =
    attrs.colspan > 1 ||
    attrs.rowspan > 1 ||
    authoredWidth !== undefined ||
    attrs.verticalAlign ||
    backgroundChanged ||
    attrs.borders ||
    attrs.margins ||
    attrs.textDirection ||
    attrs.noWrap === true;

  if (!hasFormatting) {
    return undefined;
  }

  const f: TableCellFormatting = {};
  if (attrs.colspan > 1) {
    f.gridSpan = attrs.colspan;
  }
  if (attrs.rowspan > 1) {
    f.vMerge = "restart";
  }
  if (authoredWidth) {
    f.width = authoredWidth;
  }
  if (attrs.verticalAlign) {
    f.verticalAlign = attrs.verticalAlign;
  }
  if (attrs.textDirection) {
    f.textDirection = attrs.textDirection;
  }
  if (attrs.noWrap === true) {
    f.noWrap = true;
  }
  if (backgroundChanged) {
    f.shading = cellShadingFromAttrs(attrs);
  }
  if (attrs.borders) {
    f.borders = writableCopy<NonNullable<TableCellFormatting["borders"]>>(
      attrs.borders,
    );
  }
  if (attrs.margins) {
    f.margins = buildCellMarginsFromAttrs(attrs.margins);
  }
  return f;
}

// ============================================================================
// TEXT BOX CONVERSION
// ============================================================================

type TextBoxBodyContentProjection =
  | { readonly type: "source-empty" }
  | { readonly type: "authored"; readonly content: TableCellBlock[] };

const isUnchangedSourceEmptyPlaceholder = (
  blocks: readonly TableCellBlock[],
): boolean => {
  const paragraph = blocks.at(0);
  if (
    blocks.length !== 1 ||
    paragraph?.type !== "paragraph" ||
    paragraph.content.length !== 0
  ) {
    return false;
  }

  return Object.keys(paragraph).every(
    (key) =>
      key === "type" ||
      key === "content" ||
      key === "paraId" ||
      key === "textId",
  );
};

const projectTextBoxBodyContent = (
  state: TextBoxAttrs["_docxTextBodyContentState"],
  blocks: TableCellBlock[],
): TextBoxBodyContentProjection => {
  switch (state.type) {
    case "source-empty":
      return isUnchangedSourceEmptyPlaceholder(blocks)
        ? { type: "source-empty" }
        : { type: "authored", content: blocks };
    case "authored":
      return { type: "authored", content: blocks };
    default: {
      const exhaustive: never = state;
      return exhaustive;
    }
  }
};

/**
 * Convert a ProseMirror textBox node back to a Paragraph wrapping a ShapeContent run.
 * The text box content becomes a Shape with textBody.
 */
function convertPMTextBox(
  node: PMNode,
  styleResolver: StyleEngine | null = null,
): Paragraph {
  const attrs = expectTextBoxAttrs(node);
  const authoredEmu = attrs._docxAuthoredEmu;
  const verticalAlign = normalizeShapeTextAnchor(attrs.verticalAlign);

  // Extract child paragraphs from the text box content
  const childBlocks: TableCellBlock[] = [];
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    switch (child.type.name) {
      case "paragraph":
        childBlocks.push(
          convertPMParagraph(child, undefined, undefined, styleResolver),
        );
        break;
      case "table":
        childBlocks.push(convertPMTable(child, undefined, styleResolver));
        break;
      case "blockSdt":
        childBlocks.push(convertPMBlockSdt(child, styleResolver));
        break;
      case "blockCustomXml":
        childBlocks.push(convertPMBlockCustomXml(child, styleResolver));
        break;
      case "preservedBlock":
        childBlocks.push({
          type: "preservedBlock",
          xml: expectPreservedBlockAttrs(child).xml,
        });
        break;
      case "blockBookmarkBoundary":
        childBlocks.push(blockBookmarkMarker(child));
        break;
      case "blockMoveRangeBoundary":
        childBlocks.push({ ...expectMoveRangeBoundaryAttrs(child) });
        break;
      case "blockCommentRangeBoundary":
        childBlocks.push({ ...expectCommentRangeBoundaryAttrs(child).marker });
        break;
      default:
        break;
    }
  });
  const textBodyContent = projectTextBoxBodyContent(
    attrs._docxTextBodyContentState,
    childBlocks,
  );
  const margins: NonNullable<NonNullable<Shape["textBody"]>["margins"]> = {};
  if (typeof attrs.marginTop === "number") {
    margins.top = emuFromPixels(
      attrs.marginTop,
      "marginTop",
      authoredEmu,
      emuToPixels,
    );
  }
  if (typeof attrs.marginBottom === "number") {
    margins.bottom = emuFromPixels(
      attrs.marginBottom,
      "marginBottom",
      authoredEmu,
      emuToPixels,
    );
  }
  if (typeof attrs.marginLeft === "number") {
    margins.left = emuFromPixels(
      attrs.marginLeft,
      "marginLeft",
      authoredEmu,
      emuToPixels,
    );
  }
  if (typeof attrs.marginRight === "number") {
    margins.right = emuFromPixels(
      attrs.marginRight,
      "marginRight",
      authoredEmu,
      emuToPixels,
    );
  }

  // Build shape with text body
  const geometryAdjustments = parseShapeGeometryAdjustments(
    attrs.geometryAdjustments,
  );
  const shape: Shape = {
    type: "shape",
    shapeType: "textBox",
    ...(attrs.shapeType ? { presetGeometry: attrs.shapeType } : {}),
    ...(geometryAdjustments === undefined ? {} : { geometryAdjustments }),
    size: {
      width: attrs.width
        ? emuFromPixels(attrs.width, "width", authoredEmu, emuToPixels)
        : 0,
      height: attrs.height
        ? emuFromPixels(attrs.height, "height", authoredEmu, emuToPixels)
        : 0,
    },
    textBody: {
      content:
        textBodyContent.type === "source-empty" ? [] : textBodyContent.content,
      ...(attrs.wordArt !== undefined ? { wordArt: attrs.wordArt } : {}),
      ...(attrs.autoFit !== undefined ? { autoFit: attrs.autoFit } : {}),
      ...(attrs.textWrap !== undefined ? { textWrap: attrs.textWrap } : {}),
      ...(verticalAlign !== undefined ? { anchor: verticalAlign } : {}),
      ...(Object.keys(margins).length > 0 ? { margins } : {}),
    },
  };

  if (attrs.textBoxId) {
    shape.id = attrs.textBoxId;
  }
  // `""` is a name someone wrote, so presence is the test, not truthiness.
  if (attrs.textBoxName !== undefined) {
    shape.name = attrs.textBoxName;
  }
  if (attrs.alt !== undefined) {
    shape.alt = attrs.alt;
  }
  if (attrs.title !== undefined) {
    shape.title = attrs.title;
  }

  const transform = readAuthoredTransform(attrs);
  if (transform) {
    shape.transform = transform;
  }

  // Convert fill color back. A color set over a gradient replaces it.
  if (attrs.fillColor) {
    shape.fill = {
      type: "solid",
      color: attrs.fillColorValue ?? { rgb: attrs.fillColor.replace("#", "") },
    };
  } else if (attrs.gradientFill?.gradient) {
    shape.fill = structuredClone(attrs.gradientFill);
  }

  // Convert outline back. `outlineStyle === "none"` is the explicit no-outline
  // sentinel: drop the `<a:ln>` even if a width lingers, matching the shape path.
  if (
    attrs.outlineStyle !== "none" &&
    attrs.outlineWidth &&
    attrs.outlineWidth > 0
  ) {
    const tbOutline: ShapeOutline = {
      width: emuFromPixels(
        attrs.outlineWidth,
        "outlineWidth",
        authoredEmu,
        emuToStrokePixels,
      ),
      dash: normalizeShapeOutlineDash(attrs.outlineStyle) ?? "solid",
    };
    if (attrs.outlineColor) {
      tbOutline.color = attrs.outlineColorValue ?? {
        rgb: attrs.outlineColor.replace("#", ""),
      };
    }
    shape.outline = tbOutline;
  }

  const wrap = textBoxWrapFromAttrs(attrs);
  if (wrap) {
    shape.wrap = wrap;
  }
  const position = imagePositionFromAttrs(attrs.position);
  if (position) {
    shape.position = position;
  }
  const anchor = restoredDrawingAnchor(attrs.anchor);
  if (anchor) {
    shape.anchor = anchor;
  }
  if (attrs._docxGroupChild) {
    shape.groupChild = {
      path: [...attrs._docxGroupChild.path],
      text: attrs._docxGroupChild.text,
      content: attrs._docxGroupChild.content,
    };
  }

  // Wrap the shape in a paragraph with a run containing ShapeContent
  const shapeContent = shapeContentFromNode({
    node,
    shape,
    captured: attrs._docxAlternateContent,
  });
  const run: Run = { type: "run", content: [shapeContent] };
  const trackedChange = attrs._docxTrackedChange;
  const inlineSdts = attrs._docxInlineSdts ?? [];
  if (inlineSdts.length > 0) {
    let wrapped: InlineSdt["content"][number] = trackedChange
      ? { type: trackedChange.type, info: trackedChange.info, content: [run] }
      : run;
    for (let index = inlineSdts.length - 1; index >= 0; index -= 1) {
      const sdtAttrs = inlineSdts[index];
      if (!sdtAttrs) {
        continue;
      }
      wrapped = {
        type: "inlineSdt",
        properties: sdtPropertiesFromAttrs(sdtAttrs),
        content: [wrapped],
      };
    }
    return {
      type: "paragraph",
      content: [wrapped],
    };
  }

  return {
    type: "paragraph",
    content: trackedChange
      ? [{ type: trackedChange.type, info: trackedChange.info, content: [run] }]
      : [run],
  };
}

/**
 * Convert a ProseMirror document back to an array of `BlockContent` blocks
 * (paragraphs, tables, and block-level content controls).
 *
 * Used for converting edited header/footer PM content back to the document
 * model.
 */
export function proseDocToBlocks(
  pmDoc: PMNode,
  baseContent?: BlockContent[],
  styles?: NonNullable<Document["package"]>["styles"],
): BlockContent[] {
  const blocks = extractBlocks(
    pmDoc,
    "resolve",
    styles ? createStyleEngine(styles) : null,
  );
  joinCommentRangesAcrossParagraphs(blocks);
  joinBookmarkRangesAcrossParagraphs(blocks);
  linkMergePropertyChanges(blocks);
  completeCommentReferences(blocks);
  const linkedSources = restoreLinkedParagraphPropertySources(blocks);
  if (baseContent) {
    restoreParagraphPropertySources(
      blocks,
      baseContent,
      linkedSources.targets,
      linkedSources.sources,
    );
  }
  return blocks;
}
