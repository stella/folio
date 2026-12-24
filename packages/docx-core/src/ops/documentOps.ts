import type { Document, DocumentBody, Paragraph } from "../model/document";
import { receiverTakesBlock as receiverTakesBlockIn } from "./deletedBreakReceiver";
import { insertionWidth, isInlineInsertion } from "./sequencing/points";
import { operationTargets as operationTargetsOf } from "./sequencing/rebase";
import {
  findStoryBody as findStoryBodyAt,
  sameStory as sameStoryAt,
  storyBody as storyBodyAt,
} from "./stories";
import type { DocumentOp, OpStory } from "./types";

export { reconcileDocumentPartRelationships } from "./comments";
export {
  addCopyOriginAncestor,
  acceptCopyOriginAncestors,
  type CopyOriginAncestorList,
  isCopyOriginAncestors,
  recordsCopyOrigin,
  rejectCopyOriginAncestors,
  shiftCopyOriginAncestors,
} from "./copyOriginAncestors";
export {
  isKeptCut,
  isKeptCutPiece,
  type KeptCutPiece,
  paragraphKeptCutsFromChanges,
  type VersionOneKept,
  type VersionOneKeptMarkers,
} from "./keptCut";
export { noteDeletionOps } from "./noteDeletion";
export { noteUsesCustomMark } from "./noteMarks";
export {
  withParagraphCopies,
  withParagraphRenderings,
} from "./paragraphCopies";
export {
  captureStoryParts,
  sectionPropertiesAt,
  storyPartsOpOf,
} from "./storyLifecycle";
export {
  documentStories,
  replaceStoryBody,
  storyLacksClosingParagraph,
} from "./stories";
export {
  locateParagraphThroughTextBoxes,
  paragraphsThroughTextBoxes,
  textBoxContentsIn,
  withTextBoxesClosed,
} from "./textBoxRouting";

// Callers name package stories; a text box's story is internal to applying
// an operation (`textBoxRouting.ts`).
export const storyBody: (document: Document, story: OpStory) => DocumentBody =
  storyBodyAt;
export const findStoryBody: (
  document: Document,
  story: OpStory,
) => DocumentBody | undefined = findStoryBodyAt;
export const sameStory: (left: OpStory, right: OpStory) => boolean =
  sameStoryAt;

/** Whether a block can take over the break `words` lose into `final`. */
export const receiverTakesBlock: (
  final: Paragraph,
  words: Paragraph,
) => boolean = receiverTakesBlockIn;
/** The paragraphs an operation names, or `undefined` where it names none. */
export const operationTargets: (
  op: DocumentOp,
) => readonly string[] | undefined = operationTargetsOf;
/** The units content inserted at one point adds, where it only adds units. */
export const inlineInsertionWidth = (op: DocumentOp): number | undefined =>
  isInlineInsertion(op) ? insertionWidth(op) : undefined;
/**
 * `@stll/docx-core/ops`: document operations over the typed model.
 *
 * The module depends on the model alone, so an editor, a server and a
 * sequencer apply operations with one implementation.
 */

export { tableCellBorderAndFillTargets } from "./tableCellTargets";
export { storyParagraphs, withBodyContent } from "./blocks";
export { locateParagraphInBlockList } from "./paragraphLocator";
export { blockControlHolding } from "./contentControls";
export {
  type DrawingAtUnit,
  drawingAtUnit,
  editableDrawings,
  readerCapturesIn,
  readerCapturesOf,
} from "./drawings";
export {
  paragraphMarkOutcome,
  retainsBoundariesOnTableSideDeletion,
} from "./blockDeletion";
export {
  type BlockBoundary,
  type BoundaryOccurrence,
  isBlockBoundary,
  planWellFormedRanges,
  type WellFormedRangePlan,
} from "./rangeBoundaries";
export { captureDocumentOp } from "./wire";
export {
  pendingSuggestionIdsIn,
  suggestedCommentIds,
  suggestedCommentOwnersInStory,
  suggestionOwnersInStory,
  suggestionRevisionIds,
  suggestionRevisionInfos,
  withoutPendingSuggestions,
} from "./suggestions";
export { defaultInsertionGap } from "./gaps";
export {
  compareGaps,
  inlineLeafSpans,
  isCommentAnchorCarrierType,
  revisionSpan,
  zeroWidthLeavesAt,
} from "./leaves";
export { mapTocBookmarkPosition } from "./tocIntent";
export { packageResourcesOpOf, referencedStyleIdsOf } from "./packageResources";
export { combineEditEffects, combineEdits } from "./edits";
export { reviewFieldsOf } from "./review";
export { paragraphVisibleTextRuns } from "./pendingJoins";
export { revisionInfosIn } from "./revisionInfo";
export {
  type CounterRevisionAuthor,
  type CounterRevisionPlan,
  CounterRevisionRefusal,
  planCounterRevisions,
} from "./counterRevision";
export { tryTrackedInsertionGroup } from "./trackedInsertionGroup";
export {
  resolveSectionChange,
  resolveSectionChanges,
  sectionRejectProperties,
  sectionResolutionPatch,
} from "./sectionReview";
export { sectionReferenceCarry } from "./sectionReferenceCarry";
export {
  paragraphPropertySnapshotToken,
  paragraphStatesItsFormatting,
  registerParagraphPropertySnapshot,
  registerStatedParagraphFormatting,
  transferParagraphPropertySnapshot,
} from "./paragraphPropertySnapshot";
export {
  applyDocumentOpEnvelope,
  applyDocumentBatches,
  applyDocumentOp,
  applyDocumentOps,
  combineRecordedRevisions,
  applyClientBatches,
  inverseMeetingDocument,
  type AppliedDocumentOp,
  type RecordedRevisionIds,
} from "./apply";
export {
  formattingEquals,
  isTextOnlyRun,
  runsMergeable,
  mergeRunContent,
} from "./runMerge";
export {
  beginTrackedInsertionCompilation,
  compileEditorIntent,
  compileParagraphFormatIntents,
  TYPED_TEXT_FORMATTING,
  createEditorIntentIdAllocator,
  paragraphVisibleText,
  physicalOffsetAtVisibleOffset,
  adjacentEditorParagraphGroups,
  editorParagraphGroupAt,
  editorParagraphGroups,
  editorParagraphGroupsThroughTextBoxes,
  editorPositionAtPhysicalPosition,
  joinPropertyChangeLink,
  physicalPositionAtEditorOffset,
  type EditorIntent,
  type NewListInstance,
  type TableIntentOperation,
  type TableRowIntentOperation,
  type TableBlockIntentOperation,
  type EditorIntentMode,
} from "./editorIntent";
export type { PasteAnnotations } from "./pasteAnchors";
export type { PastedBlock } from "./pastedBlocks";
export {
  DocumentOpsContractError,
  normalizeForOps,
  validateOpsDocument,
} from "./contract";
export {
  type CommentReferenceOffset,
  commentReferenceOffsets,
  OBJECT_REPLACEMENT_CHARACTER,
  paragraphContentVerdict,
  paragraphHoldsContent,
  paragraphHoldsContentOnceAccepted,
  paragraphLength,
  paragraphLogicalText,
  type ParagraphContentVerdict,
  type ZeroWidthItem,
} from "./offsets";
export { isPreservedAnnotationMarker } from "../xml/preservedAnnotationMarkers";
export {
  planTrackedReplace,
  type PlanTrackedReplaceOptions,
} from "./rangeReplacement";
export {
  BATCH_REJECTION_REASONS,
  BATCH_WIRE_OP_TYPES,
  EXCLUSIVE_PARTS,
  MAX_BATCH_WIRE_BYTES,
  BatchRejection,
  parseDocumentBatch,
  validateDocumentBatch,
  validateSequencedBatch,
  type BatchRejectionReason,
  type DocumentBatch,
  type ExclusivePart,
  type SequencedBatch,
  type SequencedOpEffect,
} from "./sequencing/envelope";
export { transformBatch } from "./sequencing/transform";
export { mapPositionOverOp, transformPosition } from "./sequencing/position";
export { applyBatch, applyClientBatch } from "./sequencing/applyBatch";
export {
  CLIENT_BATCH_KINDS,
  type ClientBatchKind,
  type ClientBatchOps,
} from "./sequencing/clientBatchKinds";
export {
  type BatchAck,
  type BatchReject,
  type BatchSubmission,
  createSequencer,
  type SequencerOptions,
} from "./sequencing/sequencer";
export {
  type ClientChangeBatch,
  type ClientDocumentChange,
  type ClientNotice,
  createClient,
} from "./sequencing/client";
export {
  DEFAULT_ID_BLOCK_SIZES,
  ID_LEASE_REFUSAL_REASONS,
  IdLeaseRefusal,
  type IdLeaseGrant,
  type IdLeaseMinted,
  type IdLeaseRefusalReason,
  type IdLeaseState,
  isWellFormedIdLeaseGrant,
} from "./sequencing/idLeases";
export {
  formatParaId,
  freshLeasedIds,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
  idLeaseHolds,
  idLeaseRemaining,
  introducedDocumentIds,
  introducedIds,
  keepSourceIdCensus,
  leasedIdCensus,
  sourceIdCensus,
  sourceIdsTakenForRevisions,
  type SourceIdCensus,
  trimIdLease,
  type IdBlock,
  type IdLease,
  type IdLeaseKind,
  type LeasedId,
  type LeasedIdCensus,
} from "./idLease";
export {
  allocateCommentAnchorIds,
  planTrackedDeletion,
  type PlanTrackedDeletionOptions,
  revisionIdDemand,
} from "./plan";
export {
  resolvedDocumentView,
  type ResolvedDocumentView,
  resolvedMarkupDocumentView,
  type ResolvedMarkupDocumentView,
} from "./resolvedView";
export type { IndependentMarkupParagraph } from "./resolve";
export {
  DOCUMENT_OP_REFUSAL_REASONS,
  DocumentOpRefusal,
  type DocumentOpRefusalReason,
} from "./refusal";
export {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  PROPERTY_REVIEW_POLICIES,
  EMPTY_PROPERTY_SETS,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  PARAGRAPH_MARK_FORMATTING_KEYS,
  REVISION_DECISIONS,
  SPLIT_HALVES,
  toOpEnvelope,
  type CommentAnchor,
  type CommentState,
  type CreateCommentOp,
  type UpdateCommentContentOp,
  type SetCommentResolutionOp,
  type DeleteCommentOp,
  type RestoreCommentStateOp,
  type HeaderFooterStory,
  type NoteStory,
  type CreateHeaderFooterOp,
  type RemoveHeaderFooterOp,
  type AddNoteOp,
  type RemoveNoteOp,
  type SetSectionPropsOp,
  type RestoreStoryPartsOp,
  type StoryParts,
  type BlockInsertionPoint,
  type TableInsertionPoint,
  type CreateNumberingInstanceOp,
  type InsertBlocksOp,
  type DeleteBlocksOp,
  type DeleteNumberingInstanceOp,
  type InsertTableOp,
  type DeleteTableOp,
  type SetContainerBlocksOp,
  type DeleteRangeOp,
  type DeleteRowOp,
  type DocumentOp,
  type DocumentOpEnvelope,
  type DocumentOpType,
  type EmptyPropertySet,
  type FormattingPatch,
  type InlineSlice,
  type InsertContentOp,
  type InsertedRunProps,
  type InsertTextOp,
  type InsertRowOp,
  type JoinBlocksOp,
  type JoinInlineOp,
  type NewIds,
  type NumberingPartState,
  type PackageResourceCopiedPart,
  type PackageResourceEntry,
  type PackageResourceEntryChange,
  type PackageResourceMapChange,
  type PackageResourcePart,
  type PackageResourceMedia,
  type PackageResources,
  type SetPackageResourcesOp,
  type OpStory,
  type ParagraphPropsPatch,
  type ParagraphReviewFields,
  type ReplaceBlocksOp,
  type ReplaceInlineOp,
  type ResolveRevisionOp,
  type RevisionDecision,
  type RevisionStamp,
  type RunPropsPatch,
  type SetContentControlOp,
  type SetCustomXmlMarkupOp,
  type SetDrawingOp,
  type SetParagraphPropsOp,
  type SetParagraphReviewOp,
  type SetRunPropsOp,
  type SetTableRowsOp,
  type TableEditOp,
  type InsertColumnOp,
  type DeleteColumnOp,
  type MergeCellsOp,
  type SplitCellOp,
  type SetTableGridOp,
  type CellPatch,
  type SetCellPropsOp,
  type SetRowPropsOp,
  type SetTablePropsOp,
  type SetTableOp,
  type SectionPropertiesState,
  type SectionMapState,
  type SectionViewEntry,
  type SectionViewState,
  type SectionEndpoint,
  type SetSectionEndpointOp,
  type SplitBlockOp,
  type SplitHalf,
  type SplitInlineOp,
  type SplitParagraphFields,
  type TextPosition,
  type ParagraphAbsorption,
  type RevisionAbsorption,
  type TouchedBlocks,
} from "./types";

export {
  type DrawingIdentities,
  freshShapeIdentity,
  withFreshDrawingIdentity,
} from "./tablePictureMove";

export {
  annotationIdsOf,
  idKey,
  packageDrawingIdentities,
  packageHoldsRevisionId,
  packageParagraphIdIndex,
  packageParagraphIds,
  paragraphIdsIn,
  storyBodyParagraphIds,
} from "./ids";

export { sharedSpaceIds, sharedSpaceTaken } from "./editorIntentCensus";

export {
  commentAnchorSequence,
  commentDocumentIssue,
  commentOpeningAtAcceptedCaret,
  freshCommentId,
  gapOutsideExhaustedComments,
  isCommentExhausted,
  orphanRootCommentIds,
  blockCommentRetirement,
  survivingComments,
  withoutCommentThreads,
  type CommentExhaustionInput,
} from "./comments";

export { planWholeParagraphReplacement } from "./wholeParagraphReplacement";

export {
  type PreservedCommentRangeMarker,
  preservedCommentRangeMarkersAt,
} from "../xml/preservedCommentRangeMarkers";
