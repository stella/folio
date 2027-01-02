import {
  type Err,
  type Ok,
  panic,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";
import { Fragment, type Node as PMNode } from "prosemirror-model";
import {
  AllSelection,
  type EditorState,
  NodeSelection,
  Selection,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { hasIllegalXmlCharacters } from "@stll/docx-core";
import {
  gridSpanInColumns,
  type LockedControlViolation,
  tableReviewGeometry,
  tableWithPhysicalColumns,
} from "@stll/docx-core/model";
import {
  adjacentEditorParagraphGroups,
  type AppliedDocumentOp,
  CLIENT_BATCH_KINDS,
  type ClientBatchKind,
  type ClientDocumentChange,
  combineRecordedRevisions,
  commentOpeningAtAcceptedCaret,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type DocumentOpRefusal,
  type DocumentOpRefusalReason,
  documentStories,
  type EditorIntent,
  type EditorIntentMode,
  findStoryBody,
  formatParaId,
  freshLeasedIds,
  ID_LEASE_KINDS,
  type IdLease,
  type InsertBlocksOp,
  type InsertContentOp,
  type InsertTextOp,
  isBlockBoundary,
  normalizeForOps,
  OP_STORIES,
  type OpStory,
  packageParagraphIdIndex,
  packageParagraphIds,
  paragraphIdsIn,
  paragraphsThroughTextBoxes,
  readerCapturesIn,
  type RecordedRevisionIds,
  type ReturningText,
  sameStory,
  type SequencedBatch,
  suggestedCommentIds,
  suggestionRevisionIds,
  suggestionRevisionInfos,
  survivingComments,
  type TextPosition,
  type TouchedBlocks,
  validateOpsDocument,
} from "@stll/docx-core/ops";

import {
  splitsGraphemeCluster,
  splitsSurrogatePair,
} from "../ai-edits/character-boundaries";
import { getTrackedChangeGroupsForIds } from "../ai-edits/read";
import {
  CommentMarkerCache,
  type ParagraphCommentMarkers,
  paragraphCommentMarkers,
  positionedCommentGaps,
  visitCommentMarkerItems,
} from "../docx/commentAnchorIndex";
import {
  copyHeaderFooterBaselineHandles,
  copyHeaderFooterPackageBaselines,
  getDocumentSourceBaseline,
} from "../docx/headerFooterVerbatim";
import { ListNormalizationCache } from "../docx/listModelNormalization";
import { copyNormalizedSourceParts } from "../docx/normalizedSourceParts";
import {
  cloneDocumentWithParagraphPropertySources,
  copyDocumentParagraphPropertySourceContract,
  getProseParagraphPropertySourceToken,
  markParagraphPropertySourceTransfers,
} from "../docx/paragraphPropertySource";
import { visitInlineContentSlots } from "../docx/paragraphTraversal";
import {
  isProtectedDocument,
  protectDocument,
  PROTECTED_READ_ONLY,
} from "../docx/protectedDocument";
import {
  createRelationshipRehomer,
  type RelationshipStory,
} from "../docx/storyRelationshipRehoming";
import { isCellMergeContinuation } from "../docx/tableParser";
import {
  referencedHeaderFooters,
  retiredHeaderFooters,
} from "../docx/unreferencedHeaderFooters";
import { calculateRowSpans } from "../docx/verticalMergeProjection";
import { BoundControlJournal } from "../internal/boundControlJournal";
import { DATA_BINDING } from "../internal/boundControls";
import { canonicalOperationStagingAccess } from "../internal/canonicalOperationStaging";
import { CANONICAL_PROJECTION_META } from "../internal/canonicalProjectionMeta";
import {
  type CanonicalTyping,
  recordCanonicalTyping,
} from "../internal/canonicalTyping";
import {
  backwardRangeAcrossGroupDrawings,
  outsideGroupDrawing,
  rangeAcrossGroupDrawings,
} from "../prosemirror/anchoredTextBoxes";
import {
  canonicalCellSelectionRanges,
  canonicalContentPosition,
  canonicalSelectionRange,
} from "../prosemirror/canonicalSelectionRange";
import { expectCommentRangeBoundaryAttrs } from "../prosemirror/commentRangeBoundaryAttrs";
import {
  markupViewSources,
  markupViewStateSources,
} from "../prosemirror/conversion/markupViewSource";
import { storyConversionOptions } from "../prosemirror/conversion/storyConversionOptions";
import {
  collectPairedBookmarkIds,
  footnoteToProseDoc,
  headerFooterToProseDoc,
  ProjectionBlockCache,
  toProseDoc,
} from "../prosemirror/conversion/toProseDoc";
import { COMMENT_RANGE_BOUNDARY_NODE_NAME } from "../prosemirror/extensions/nodes/CommentRangeBoundaryExtension";
import { heldUnreferencedNotes as notesHeldWithoutReference } from "../prosemirror/noteReferenceReview";
import { runFormattingPatchFromMarks } from "../prosemirror/runFormattingFromMarks";
import {
  CANONICAL_CONDITION,
  CANONICAL_RULE,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type {
  CanonicalSaveHeaderFooters,
  CanonicalSaveSnapshot,
} from "../types/canonicalSave";
import type {
  BlockContent,
  Comment,
  Document,
  Paragraph,
  PropertyChangeInfo,
  StyleDefinitions,
} from "../types/document";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import { itemBefore } from "../utils/listItems";
import { runEveryStep } from "../utils/runEveryStep";
import { rehomedIntent, rehomedOp } from "./canonicalContentPlacement";
import { CanonicalIdLease, namedRevisionIds } from "./canonicalIdLease";
import {
  type CanonicalInlineCommentContext,
  type CanonicalInlineProjectionArgs,
  canonicalNativeCells,
  InlineProjectionCache,
  projectCanonicalInline,
} from "./canonicalInlineProjection";
import { normalizeCanonicalListRendering } from "./canonicalListRendering";
import {
  CANONICAL_ADMISSION,
  type CanonicalAdmission,
  carryDrawingCaptures,
  lockMessage,
} from "./canonicalLockGuard";
import {
  type CanonicalMutationOps,
  DEFAULT_CANONICAL_MUTATION_OPS,
} from "./canonicalMutationOps";
import {
  type BlockParagraph,
  type ParagraphAddress,
  ParagraphIdIndex,
  type ParagraphInline,
  type ParagraphSlot,
  type ProjectedBlock,
  sameIdOrder,
  storyFactContributions,
  type StoryProjectionFacts,
} from "./canonicalProjectionBlocks";
import { groundForDocumentOpRefusal } from "./canonicalRefusalGrounds";
import {
  type CanonicalSeedIssue,
  unsupportedEditReason,
  unsupportedSeedReason,
} from "./canonicalSeedContent";
import { restoreCanonicalSelection } from "./canonicalSelection";
import {
  type BlockRestores,
  blockRestores,
  type CanonicalSourceRestore,
  canonicalSourceRestores,
  eligibleRestores,
  normalizeCanonicalSource,
  restoreSourceBlocks,
  withUneditedSourceRestored,
} from "./canonicalSourceNormalization";
import { mapTocSelection } from "./canonicalTocSelection";
import { leavesUnwritableBlock } from "./canonicalWritability";
import { controlEdgesAt } from "./controlEdges";
import {
  instructionViolationBetween,
  instructionViolationMessage,
  outsideFieldInstruction,
} from "./fieldInstructions";
import {
  preserveOwnedSources,
  preservePropertySources,
  preservePropertySourcesWholeStories,
} from "./propertySourcePreservation";

const CanonicalSessionErrorBase: TaggedErrorClass<"CanonicalSessionError"> =
  TaggedError("CanonicalSessionError");

export class CanonicalSessionError extends CanonicalSessionErrorBase<{
  message: string;
  reason: "refused" | "noChange";
  ground: CanonicalRefusalGround;
}> {}

const INVALID_REQUEST: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.invalidRequest,
};
const STALE: CanonicalRefusalGround = { condition: CANONICAL_CONDITION.stale };
const INTERNAL: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.internal,
};
const COMPOSING: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.composing,
};
const ID_SPACE: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.idSpace,
};
const HOST_TRANSACTION: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.hostTransaction,
};

/**
 * The ground of an edit whose result the session cannot hold. Comments and
 * anchors that are no valid set, and a story left with no block, are a
 * request the document does not allow. Content no operation writes (an
 * unstructured field character, text holding a tab or a line feed, a block
 * of no kind the model has) can come only from an operation the session
 * applied wrongly: the operations refuse such text and write fields whole.
 */
const editIssueGround = (issue: CanonicalSeedIssue): CanonicalRefusalGround =>
  issue.kind === "content" ? INTERNAL : INVALID_REQUEST;

/** The ids of the comments whose range or reference lies in a story. */
const commentIdsAnchoredIn = (
  document: Document,
  story: OpStory,
): Set<number> => {
  const ids = new Set<number>();
  const visit = (value: unknown): void => {
    if (typeof value !== "object" || value === null) return;
    if (Array.isArray(value)) {
      for (const item of value) visit(item);
      return;
    }
    const record = value as Record<string, unknown>;
    const id = record["id"];
    if (
      (record["type"] === "commentRangeStart" ||
        record["type"] === "commentRangeEnd" ||
        record["type"] === "commentReference") &&
      typeof id === "number"
    )
      ids.add(id);
    for (const child of Object.values(record)) visit(child);
  };
  visit(findStoryBody(document, story)?.content);
  return ids;
};

/** A refusal under the gap, rule or condition it belongs to. */
const refuse = (message: string, ground: CanonicalRefusalGround) =>
  Result.err(new CanonicalSessionError({ ground, message, reason: "refused" }));
/** A refusal the document operations stated, under its reason's ground. */
const refuseOp = ({
  reason,
  message,
}: {
  reason: DocumentOpRefusalReason;
  message: string;
}) => refuse(message, groundForDocumentOpRefusal(reason));
/** A change a content control's lock forbids: the document's rule, not a gap. */
const lockRefusal = (violation: LockedControlViolation) =>
  Result.err(
    new CanonicalSessionError({
      ground: { rule: CANONICAL_RULE.contentControlLock },
      message: `Refused: ${lockMessage(violation)}`,
      reason: "refused",
    }),
  );
/** A request that changes nothing: not a refusal, and never shown. */
const noChange = (message: string) =>
  Result.err(
    new CanonicalSessionError({
      ground: INVALID_REQUEST,
      message,
      reason: "noChange",
    }),
  );

/** What the session says for an intent the compiler or the engine refused. */
const intentRefusal = ({
  reason,
  message,
}: {
  reason: DocumentOpRefusalReason;
  message: string;
}) => {
  if (reason === DOCUMENT_OP_REFUSAL_REASONS.NO_CHANGE)
    return noChange(message);
  return refuseOp({ reason, message });
};

const COMMENT_OPERATION_TYPES: ReadonlySet<DocumentOp["type"]> = new Set([
  DOCUMENT_OP_TYPES.CREATE_COMMENT,
  DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
  DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
  DOCUMENT_OP_TYPES.DELETE_COMMENT,
  DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE,
]);

/** The story an operation edits, or null for one that edits the package. */
const operationStory = (op: DocumentOp): OpStory | null => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
    case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
      return null;
    default: {
      if ("story" in op) return op.story;
      if ("at" in op) return op.at.story;
      if ("from" in op) return op.from.story;
      const unreachable: never = op;
      return unreachable;
    }
  }
};

/**
 * An edit inside a header or footer: the selective save writes every header
 * and footer part whole, and declines one that needs a resource of its own,
 * so the edit leaves the body's paragraph splice standing.
 */
const editsHeaderFooter = (op: DocumentOp): boolean => {
  const story = operationStory(op);
  return (
    story !== null &&
    story !== OP_STORIES.MAIN &&
    (story.kind === "header" || story.kind === "footer")
  );
};

const operationChangesPackage = (op: DocumentOp): boolean => {
  const story = operationStory(op);
  return (
    story === null ||
    (!sameStory(story, OP_STORIES.MAIN) && !editsHeaderFooter(op))
  );
};

const operationChangesStructure = (op: DocumentOp): boolean => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.DELETE_BLOCKS:
    case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
    case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
    case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
    case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
    case DOCUMENT_OP_TYPES.INSERT_TABLE:
    case DOCUMENT_OP_TYPES.DELETE_TABLE:
    case DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP:
    case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS:
    case DOCUMENT_OP_TYPES.INSERT_ROW:
    case DOCUMENT_OP_TYPES.DELETE_ROW:
    case DOCUMENT_OP_TYPES.SET_TABLE_ROWS:
    case DOCUMENT_OP_TYPES.INSERT_COLUMN:
    case DOCUMENT_OP_TYPES.DELETE_COLUMN:
    case DOCUMENT_OP_TYPES.MERGE_CELLS:
    case DOCUMENT_OP_TYPES.SPLIT_CELL:
    case DOCUMENT_OP_TYPES.SET_TABLE:
    case DOCUMENT_OP_TYPES.RESOLVE_REVISION:
    // Table, row and cell properties and the grid sit outside every paragraph,
    // so a save that splices changed paragraphs cannot carry them.
    case DOCUMENT_OP_TYPES.SET_TABLE_GRID:
    case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
    case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
    case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
    // A row's or cell's own revision sits outside every paragraph too.
    case DOCUMENT_OP_TYPES.SET_REVISION_INFO:
    // A block-level control's properties sit outside its paragraphs.
    case DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL:
      return true;
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
    case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
      return true;
    case DOCUMENT_OP_TYPES.INSERT_TEXT:
    case DOCUMENT_OP_TYPES.INSERT_CONTENT:
    case DOCUMENT_OP_TYPES.DELETE_RANGE:
    case DOCUMENT_OP_TYPES.SPLIT_INLINE:
    case DOCUMENT_OP_TYPES.JOIN_INLINE:
    case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
    case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
    case DOCUMENT_OP_TYPES.REPLACE_INLINE:
    // A drawing sits in its paragraph's runs.
    case DOCUMENT_OP_TYPES.SET_DRAWING:
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
      return false;
    default: {
      const unreachable: never = op;
      return unreachable;
    }
  }
};

const operationChangesBodyProjection = (op: DocumentOp): boolean => {
  switch (op.type) {
    case DOCUMENT_OP_TYPES.CREATE_COMMENT:
    case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
    case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
    case DOCUMENT_OP_TYPES.DELETE_COMMENT:
    case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
    case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
    case DOCUMENT_OP_TYPES.ADD_NOTE:
    case DOCUMENT_OP_TYPES.REMOVE_NOTE:
    case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
    case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
    case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
    case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
    case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
      return true;
    default: {
      if ("story" in op) return sameStory(op.story, OP_STORIES.MAIN);
      if ("at" in op) return sameStory(op.at.story, OP_STORIES.MAIN);
      if ("from" in op) return sameStory(op.from.story, OP_STORIES.MAIN);
      const unreachable: never = op;
      return unreachable;
    }
  }
};

export type CanonicalSelection = {
  type: "text" | "inlineNode" | "cell" | "all";
  anchor: TextPosition;
  head: TextPosition;
  /**
   * Which of the editor positions one text position stands for each edge
   * took, counted in document order, when there are several: inside a
   * container's end and just after it are one text position. Absent: the
   * first.
   */
  anchorSeam?: number;
  headSeam?: number;
};
export type CanonicalOrigin = "input" | "undo" | "redo" | "remote";
/**
 * What a commit does to the session's undo history once published: `opened`
 * a new undo step, `joined` the step the previous input opened (typing on
 * within the grouping window), or walked the history back (`undo`) or
 * forward (`redo`); a `remote` commit, another actor's sequenced edit, adds
 * no step. A host that keeps its own undo stack adds one entry per `opened`
 * commit and removes the steps `onHistoryDrop` reports, so both stacks stay
 * the same length.
 */
export type CanonicalHistoryEffect =
  "opened" | "joined" | "undo" | "redo" | "remote";
/**
 * Local history steps a remote edit made unusable, counted from the bottom
 * of each stack: an undo step whose inverse no longer rebases over the remote
 * edit is dropped with every step beneath it, never forced.
 */
export type CanonicalHistoryDrop = { undo: number; redo: number };
/**
 * One settled batch of a commit: its operations apply as one list and
 * settle their cuts at its end. `opId` names it across actors: a fresh id for
 * a local commit's batch (`input`, `undo`, `redo`), the sequenced batch's own
 * id for a `remote` one. `kind` says how it applies, as `applyClientBatches`
 * replays a commit: a local commit's batches are edits; a `remote` one's are
 * the client change's own, whose recorded inverses apply by inspection.
 */
export type CanonicalBatch = {
  opId: string;
  kind: ClientBatchKind;
  ops: readonly DocumentOp[];
};
/**
 * One published commit, as another actor would apply it: its batches against
 * the document before it, folded in turn, their inverse, the session version
 * it reached and where it came from.
 */
export type CanonicalCommittedBatch = {
  batches: readonly CanonicalBatch[];
  inverse: readonly DocumentOp[];
  version: number;
  origin: CanonicalOrigin;
  /** A person typed, composed or pasted what the batches put in. */
  typed?: true;
};
export type CanonicalSessionMode =
  { type: "editing" } | { type: "suggesting"; author: string };

/**
 * Which source gap an editor position names where invisible markers (comment
 * ranges, bookmarks, permission ranges, proofing marks) share it: a caret
 * takes the gap typed text takes (the seam's own gap); `afterMarkers` takes the
 * seam's last gap and `beforeMarkers` its first.
 */
export type CanonicalAddressEdge = "caret" | "afterMarkers" | "beforeMarkers";

type CanonicalProjectionOptions = {
  doc: PMNode;
  story: OpStory;
  /** The story's blocks the projection was made from. */
  content: readonly BlockContent[];
  /** One per top-level node of `doc`, in order. */
  blocks: readonly ProjectedBlock[];
  index: ParagraphIdIndex;
  facts: StoryProjectionFacts;
  /**
   * Whether the next projection may keep this one's blocks: each top-level
   * node was projected from the story block at its index alone, and no two
   * source paragraphs share an id.
   */
  reusable: boolean;
};

/** Paragraph gaps bind logical units and source zero-width ordinals to PM positions. */
class CanonicalProjection {
  readonly doc: PMNode;
  readonly story: OpStory;
  readonly content: readonly BlockContent[];
  readonly blocks: readonly ProjectedBlock[];
  readonly index: ParagraphIdIndex;
  readonly facts: StoryProjectionFacts;
  readonly reusable: boolean;
  /** Where each top-level node starts. */
  private readonly starts: readonly number[];
  private readonly addresses: Map<string, ParagraphAddress>;

  constructor(
    options: CanonicalProjectionOptions,
    /** What a projection of an equal document already worked out. */
    held?: {
      starts: readonly number[];
      addresses: Map<string, ParagraphAddress>;
    },
  ) {
    this.doc = options.doc;
    this.story = options.story;
    this.content = options.content;
    this.blocks = options.blocks;
    this.index = options.index;
    this.facts = options.facts;
    this.reusable = options.reusable;
    this.addresses = held?.addresses ?? new Map();
    if (held !== undefined) {
      this.starts = held.starts;
      return;
    }
    const starts: number[] = [];
    let position = 0;
    for (let child = 0; child < this.doc.childCount; child += 1) {
      starts.push(position);
      position += this.doc.child(child).nodeSize;
    }
    this.starts = starts;
  }

  /**
   * The same projection held as `doc`, a document equal to this one's. A
   * commit's transaction ends on a document equal to the projection it staged,
   * sharing the blocks it left; holding that document lets the next commit see
   * the state it was given is the projection without comparing every node.
   */
  heldAs(doc: PMNode): CanonicalProjection {
    return new CanonicalProjection(
      {
        doc,
        story: this.story,
        content: this.content,
        blocks: this.blocks,
        index: this.index,
        facts: this.facts,
        reusable: this.reusable,
      },
      { starts: this.starts, addresses: this.addresses },
    );
  }

  /**
   * A paragraph's address, its text and gaps aligned on the first address:
   * refused when its source and its editor node do not align.
   */
  private addressOf(
    block: number,
    paragraph: number,
  ): Result<ParagraphAddress, CanonicalSessionError> {
    const entry =
      this.blocks[block]?.paragraphs[paragraph] ??
      panic("Missing canonical paragraph");
    const known = this.addresses.get(entry.blockId);
    if (known !== undefined) return Result.ok(known);
    const inline = entry.inline();
    if (inline.isErr()) return Result.err(inlineRefusal(inline.error));
    const address: ParagraphAddress = {
      blockId: entry.blockId,
      container: entry.container ?? this.content,
      start:
        (this.starts[block] ?? panic("Missing block start")) + entry.offset,
      text: inline.value.text,
      gaps: inline.value.gaps,
      node: entry.node,
      source: entry.source,
    };
    this.addresses.set(entry.blockId, address);
    return Result.ok(address);
  }

  /** {@link addressOf}, none for a paragraph it refuses. */
  private alignedAddressOf(
    block: number,
    paragraph: number,
  ): ParagraphAddress | undefined {
    const address = this.addressOf(block, paragraph);
    return address.isOk() ? address.value : undefined;
  }

  /**
   * The paragraph whose content holds `position`, its ends included: a
   * story paragraph, or one in a text box the story draws, which the
   * projection lists after its host as the story's own.
   */
  private paragraphAround(position: number): ParagraphAddress | undefined {
    const slot = this.slotAround(position);
    return slot === undefined
      ? undefined
      : this.alignedAddressOf(slot.block, slot.paragraph);
  }

  /** Where {@link paragraphAround}'s paragraph stands. */
  private slotAround(position: number): ParagraphSlot | undefined {
    // The last top-level node starting before the position.
    let low = 0;
    let high = this.starts.length - 1;
    let block = -1;
    while (low <= high) {
      const middle = (low + high) >> 1;
      if ((this.starts[middle] ?? 0) < position) {
        block = middle;
        low = middle + 1;
      } else high = middle - 1;
    }
    const paragraphs = this.blocks[block]?.paragraphs;
    if (paragraphs === undefined) return undefined;
    const relative = position - (this.starts[block] ?? 0);
    low = 0;
    high = paragraphs.length - 1;
    let found = -1;
    while (low <= high) {
      const middle = (low + high) >> 1;
      if ((paragraphs[middle]?.offset ?? 0) <= relative) {
        found = middle;
        low = middle + 1;
      } else high = middle - 1;
    }
    const paragraph = paragraphs[found];
    if (
      paragraph === undefined ||
      relative > paragraph.offset + paragraph.node.content.size
    )
      return undefined;
    return { block, paragraph: found };
  }

  addressAt(
    position: number,
    edge: CanonicalAddressEdge = "caret",
  ): Result<TextPosition, CanonicalSessionError> {
    // A position no text position names is no input the session can take,
    // in a text box as in the story: one between blocks or at a box's edge,
    // inside an indivisible inline element or a character. The paragraphs
    // of text boxes are addressed with the story's own.
    const unaddressed = (message: string) =>
      refuse(message, { condition: CANONICAL_CONDITION.invalidRequest });
    if (!Number.isInteger(position))
      return unaddressed("The input position is not an integer.");
    position = canonicalContentPosition(this.doc, position);
    const slot = this.slotAround(position);
    if (slot === undefined)
      return unaddressed("The input is outside a plain paragraph.");
    const address = this.addressOf(slot.block, slot.paragraph);
    if (address.isErr()) return address;
    const paragraph = address.value;
    const relative = position - paragraph.start;
    const offset = paragraph.gaps.offsetOf(relative);
    if (offset < 0)
      return unaddressed("The input splits an indivisible inline element.");
    if (splitsSurrogatePair(paragraph.text, offset))
      return unaddressed("The input would split a surrogate pair.");
    const gaps =
      paragraph.gaps.at(offset) ?? panic("Missing canonical boundary");
    // A gap carries its seam: the ordinals its editor position stands for.
    const gap =
      gaps.find((entry) => entry.position === relative) ??
      panic("Missing canonical native gap");
    let ordinal = gap.zeroWidthBefore;
    if (edge === "afterMarkers") ordinal = gap.last;
    if (edge === "beforeMarkers") ordinal = gap.first;
    return Result.ok({
      story: this.story,
      blockId: paragraph.blockId,
      offset,
      ...(gaps.length > 1 || ordinal > 0 || gap.first !== gap.last
        ? { zeroWidthBefore: ordinal }
        : {}),
    });
  }

  /** Map an insertion in accepted text without drawing it into a comment that opens there. */
  acceptedCaretAt(
    position: number,
  ): Result<TextPosition, CanonicalSessionError> {
    const address = this.addressAt(position);
    if (address.isErr() || this.facts.rangedIds.size === 0) return address;
    const source = this.paragraph(address.value.blockId)?.source;
    if (source === undefined) return address;
    const opening = commentOpeningAtAcceptedCaret(source, {
      offset: address.value.offset,
      zeroWidthBefore: address.value.zeroWidthBefore ?? 0,
    });
    return opening === undefined
      ? address
      : Result.ok({ ...address.value, ...opening });
  }

  /**
   * The source gaps a selection from `from` to `to` replaces between. Its
   * edges stay inside the markers beside them, so replacing exactly the
   * words a comment covers keeps the comment on the new text. A selection of
   * a paragraph's whole text takes that paragraph's markers with it: an edge
   * at the very start of a paragraph whose text the selection covers to its
   * end reaches before the markers there, and an edge at the very end of a
   * paragraph the selection covers from its start reaches after them, so a
   * comment on nothing but the replaced text is emptied, as removing the
   * text would empty it.
   */
  rangeEdgesAt(
    from: number,
    to: number,
  ): { start: CanonicalAddressEdge; end: CanonicalAddressEdge } {
    const paragraphOf = (position: number) =>
      this.paragraphAround(canonicalContentPosition(this.doc, position));
    const first = paragraphOf(from);
    const last = paragraphOf(to);
    const startsWhole =
      first !== undefined &&
      canonicalContentPosition(this.doc, from) === first.start &&
      canonicalContentPosition(this.doc, to) >=
        first.start + first.node.content.size;
    const endsWhole =
      last !== undefined &&
      canonicalContentPosition(this.doc, to) ===
        last.start + last.node.content.size &&
      canonicalContentPosition(this.doc, from) <= last.start;
    return {
      start: startsWhole ? "beforeMarkers" : "afterMarkers",
      end: endsWhole ? "afterMarkers" : "beforeMarkers",
    };
  }

  inputAddressAt(
    position: number,
    edge: CanonicalAddressEdge = "caret",
  ): Result<TextPosition, CanonicalSessionError> {
    const address = this.addressAt(position, edge);
    if (address.isErr()) return address;
    // Addressing the position aligned its paragraph.
    const paragraph = this.paragraph(address.value.blockId);
    if (paragraph === undefined) panic("Input lost its paragraph.");
    // Nothing goes between a group drawing and its text boxes, and a range
    // ending on the drawing takes them with it.
    const destination = outsideGroupDrawing(this.doc, position);
    return destination === position
      ? address
      : this.addressAt(destination, edge);
  }

  positionAt(
    address: TextPosition,
    seam = 0,
  ): Result<number, CanonicalSessionError> {
    const slot = sameStory(address.story, this.story)
      ? this.index.get(address.blockId)
      : undefined;
    let paragraph: ParagraphAddress | undefined;
    if (slot !== undefined && slot.paragraph >= 0) {
      const aligned = this.addressOf(slot.block, slot.paragraph);
      if (aligned.isErr()) return Result.err(aligned.error);
      paragraph = aligned.value;
    }
    if (
      !sameStory(address.story, this.story) ||
      paragraph === undefined ||
      !Number.isInteger(address.offset) ||
      address.offset < 0 ||
      address.offset > paragraph.text.length ||
      splitsSurrogatePair(paragraph.text, address.offset)
    ) {
      return refuse(
        "The canonical selection is outside a plain paragraph.",
        INVALID_REQUEST,
      );
    }
    const gaps =
      paragraph.gaps.at(address.offset) ?? panic("Missing canonical boundary");
    // An ordinal a seam's editor position stands for, not only the seam's own.
    const lastOrdinal = (gaps.at(-1) ?? panic("Missing canonical seam")).last;
    // No ordinal stated: after every zero-width leaf at the offset.
    const ordinal = address.zeroWidthBefore ?? lastOrdinal;
    const seams = gaps.filter(
      ({ zeroWidthBefore }) => zeroWidthBefore === ordinal,
    );
    const gap =
      seams.at(seam) ??
      seams.at(0) ??
      gaps.find(({ first, last }) => first <= ordinal && ordinal <= last);
    if (!Number.isInteger(ordinal) || ordinal < 0 || ordinal > lastOrdinal)
      return refuse(
        "The canonical selection is outside a paragraph gap.",
        INVALID_REQUEST,
      );
    if (gap === undefined)
      return refuse(
        "This source gap is inside a collapsed or erased inline boundary and has no editor position.",
        INVALID_REQUEST,
      );
    return Result.ok(paragraph.start + gap.position);
  }

  selectionAt(
    state: Pick<EditorState, "doc" | "selection">,
  ): Result<CanonicalSelection, CanonicalSessionError> {
    const selection = state.selection;
    let type: CanonicalSelection["type"];
    let anchorPosition = selection.anchor;
    let headPosition = selection.head;
    if (selection instanceof TextSelection) type = "text";
    else if (selection instanceof CellSelection) {
      type = "cell";
      anchorPosition =
        Selection.atStart(
          selection.$anchorCell.nodeAfter ?? panic("Missing anchor cell"),
        ).from +
        selection.$anchorCell.pos +
        1;
      headPosition =
        Selection.atEnd(
          selection.$headCell.nodeAfter ?? panic("Missing head cell"),
        ).to +
        selection.$headCell.pos +
        1;
    } else if (
      selection instanceof NodeSelection &&
      selection.node.isInline &&
      selection.node.isAtom &&
      selection.node.type.name !== "noteMarker"
    )
      type = "inlineNode";
    else if (selection instanceof AllSelection) {
      type = "all";
      const range = canonicalSelectionRange(state);
      anchorPosition = range.from;
      headPosition = range.to;
    } else
      return refuse(
        "Canonical input requires text, an inline atom, or the whole document selection.",
        INVALID_REQUEST,
      );
    const anchor = this.addressAt(anchorPosition);
    if (anchor.isErr()) return anchor;
    const collapsed = anchorPosition === headPosition;
    const head = collapsed ? anchor : this.addressAt(headPosition);
    if (head.isErr()) return head;
    const anchorSeam = this.seamOf(anchorPosition, anchor.value);
    const headSeam = collapsed
      ? anchorSeam
      : this.seamOf(headPosition, head.value);
    return Result.ok({
      type,
      anchor: anchor.value,
      head: head.value,
      ...(anchorSeam > 0 ? { anchorSeam } : {}),
      ...(headSeam > 0 ? { headSeam } : {}),
    });
  }

  /**
   * Which of the editor positions `address` stands for `position` is, in
   * document order: more than one when a container boundary sits between
   * them, as inside an inline control's end and just after it.
   */
  seamOf(position: number, address: TextPosition): number {
    const normalized = canonicalContentPosition(this.doc, position);
    const slot = this.slotAround(normalized);
    if (slot === undefined) return 0;
    const paragraph = this.addressOf(slot.block, slot.paragraph);
    if (paragraph.isErr()) return 0;
    const gaps = paragraph.value.gaps.at(address.offset) ?? [];
    const ordinal = address.zeroWidthBefore ?? gaps.at(-1)?.last ?? 0;
    const relative = normalized - paragraph.value.start;
    return Math.max(
      gaps
        .filter(({ zeroWidthBefore }) => zeroWidthBefore === ordinal)
        .findIndex((gap) => gap.position === relative),
      0,
    );
  }

  /** The first paragraph the projection addresses, in document order. */
  get firstParagraph(): ParagraphAddress | undefined {
    const block = this.blocks.findIndex(
      ({ paragraphs }) => paragraphs.length > 0,
    );
    return block < 0 ? undefined : this.alignedAddressOf(block, 0);
  }

  sourceBlockOf(id: string): number | undefined {
    const slot = this.index.get(id);
    if (!slot) return undefined;
    const { block: displayBlock, paragraph } = slot;
    // Reused blocks can shift, but their display and source ordinals always agree.
    if (this.reusable || paragraph < 0) return displayBlock;
    return this.blocks[displayBlock]?.paragraphs[paragraph]?.sourceBlock;
  }

  /** A paragraph's address; none for one the projection cannot align. */
  paragraph(blockId: string): ParagraphAddress | undefined {
    const slot = this.index.get(blockId);
    if (slot === undefined || slot.paragraph < 0) return undefined;
    return this.alignedAddressOf(slot.block, slot.paragraph);
  }

  /** The paragraph whose node starts at `before`. */
  paragraphStartingAt(before: number): ParagraphAddress | undefined {
    const paragraph = this.paragraphAround(before + 1);
    return paragraph?.start === before + 1 ? paragraph : undefined;
  }

  nextParagraphInContainer(blockId: string): ParagraphAddress | undefined {
    const slot = this.index.get(blockId);
    if (slot === undefined || slot.paragraph < 0) return undefined;
    const paragraph = this.alignedAddressOf(slot.block, slot.paragraph);
    if (paragraph === undefined) return undefined;
    // The block after it in its container, past the paragraphs of a text box
    // the paragraph draws, which the projection lists after it.
    const index = paragraph.container.indexOf(paragraph.source);
    if (index >= 0) {
      // Range boundaries standing between the blocks are no blocks a merge
      // stops at, unless the paragraph ends a section.
      let at = index + 1;
      while (
        paragraph.source.sectionProperties === undefined &&
        paragraph.container[at] !== undefined &&
        isBlockBoundary(paragraph.container[at] ?? panic("A block is listed."))
      )
        at += 1;
      const following = paragraph.container[at];
      if (following?.type !== "paragraph" || following.paraId === undefined)
        return undefined;
      const address = this.paragraph(following.paraId);
      return address?.container === paragraph.container ? address : undefined;
    }
    let block = slot.block;
    let next = slot.paragraph + 1;
    while (
      block < this.blocks.length &&
      next >= (this.blocks[block]?.paragraphs.length ?? 0)
    ) {
      block += 1;
      next = 0;
    }
    if (block >= this.blocks.length) return undefined;
    const following = this.alignedAddressOf(block, next);
    return paragraph.container === following?.container ? following : undefined;
  }
}

type ChangedStoriesOptions = { document: Document; previous: Document };
/** Immutable operations retain content identities for every untouched story. */
const changedStories = ({
  document,
  previous,
}: ChangedStoriesOptions): OpStory[] => {
  const stories: OpStory[] = [];
  if (document.package.document.content !== previous.package.document.content)
    stories.push(OP_STORIES.MAIN);
  for (const kind of ["header", "footer"] as const) {
    const parts =
      kind === "header" ? document.package.headers : document.package.footers;
    const prior =
      kind === "header" ? previous.package.headers : previous.package.footers;
    if (parts === prior) continue;
    for (const [rId, body] of parts ?? []) {
      if (body.content !== prior?.get(rId)?.content)
        stories.push({ kind, rId });
    }
  }
  for (const kind of ["footnote", "endnote"] as const) {
    const notes =
      kind === "footnote"
        ? document.package.footnotes
        : document.package.endnotes;
    const prior =
      kind === "footnote"
        ? previous.package.footnotes
        : previous.package.endnotes;
    if (notes === prior) continue;
    const priorById = new Map(prior?.map((note) => [note.id, note]));
    for (const note of notes ?? []) {
      const original = priorById.get(note.id);
      if (
        note.content !== original?.content ||
        note.noteType !== original?.noteType
      )
        stories.push({ kind, id: note.id });
    }
  }
  return stories;
};

/** A session's projection pieces, reused by every projection of its stories. */
type StoryProjectionCaches = {
  /** The main story's converted blocks. */
  blocks: ProjectionBlockCache;
  /** Each paragraph's gaps, by its source and editor node. */
  inline: InlineProjectionCache;
  /** Each story's normalized list rendering, by block and the counters before it. */
  lists: ListNormalizationCache;
  /** Each paragraph's comment markers, by its source. */
  comments: CommentMarkerCache;
};

export const newStoryProjectionCaches = (): StoryProjectionCaches => ({
  blocks: new ProjectionBlockCache(),
  inline: new InlineProjectionCache(),
  lists: new ListNormalizationCache(),
  comments: new CommentMarkerCache(),
});

type ProjectStoryOptions = {
  document: Document;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  story?: OpStory;
  /** What earlier projections converted, kept by its session. */
  caches?: StoryProjectionCaches;
  /** A projection of the story whose top-level blocks this one may keep. */
  previous?: CanonicalProjection;
  /**
   * Align each paragraph's source with its node when the paragraph is first
   * addressed, not now, unless it holds comments: for a session opening a
   * story, which addresses few of its paragraphs before an edit.
   */
  deferInline?: boolean;
};

/** Whether a paragraph anchors a text box, which converts to a block of its own. */
const holdsTextBox = (paragraph: Paragraph): boolean => {
  let found = false;
  visitInlineContentSlots(paragraph, ({ item }) => {
    if (
      item.type === "run" &&
      item.content.some(
        (content) =>
          content.type === "shape" && content.shape.textBody !== undefined,
      )
    )
      found = true;
  });
  return found;
};

/**
 * The selection a publish shows, read back as addresses, with the
 * transaction's text selection moved to exactly where those addresses place
 * it. Undo and redo restore a selection by its addresses, so a publish must
 * show the position its address gives back: one of several editor positions
 * an address names (either side of a link's edge) becomes the one restoring
 * gives, and a position no address names (inside a character, or where an
 * unplaceable selection fell back) moves to the nearest one that has one.
 */
const placeShownSelection = (
  transaction: Transaction,
  projection: CanonicalProjection,
): CanonicalSelection | undefined => {
  const current = transaction.selection;
  if (current instanceof TextSelection) {
    const size = transaction.doc.content.size;
    const nearestAddressable = (position: number): number | undefined => {
      for (let distance = 0; distance <= size; distance += 1)
        for (const candidate of [position - distance, position + distance])
          if (
            candidate >= 0 &&
            candidate <= size &&
            projection.addressAt(candidate).isOk()
          )
            return candidate;
      return undefined;
    };
    const anchor = nearestAddressable(current.anchor);
    const head = nearestAddressable(current.head);
    if (anchor === undefined || head === undefined) return undefined;
    const addressed = {
      anchor: projection.addressAt(anchor).unwrap(),
      head: projection.addressAt(head).unwrap(),
    };
    const seams = {
      anchorSeam: projection.seamOf(anchor, addressed.anchor),
      headSeam: projection.seamOf(head, addressed.head),
    };
    const placed = {
      anchor: projection.positionAt(addressed.anchor, seams.anchorSeam),
      head: projection.positionAt(addressed.head, seams.headSeam),
    };
    if (placed.anchor.isErr() || placed.head.isErr()) return undefined;
    if (
      placed.anchor.value !== current.anchor ||
      placed.head.value !== current.head
    )
      transaction.setSelection(
        TextSelection.create(
          transaction.doc,
          placed.anchor.value,
          placed.head.value,
        ),
      );
    return {
      type: "text",
      ...addressed,
      ...(seams.anchorSeam > 0 ? { anchorSeam: seams.anchorSeam } : {}),
      ...(seams.headSeam > 0 ? { headSeam: seams.headSeam } : {}),
    };
  }
  const read = projection.selectionAt(transaction);
  return read.isOk() ? read.value : undefined;
};

/**
 * A projected paragraph the document does not hold, or holds once for two:
 * the projection and the document it was made from are out of step, a defect
 * of the session.
 */
const structureRefusal = () =>
  new CanonicalSessionError({
    ground: INTERNAL,
    reason: "refused",
    message: "The projection changed paragraph structure.",
  });

/** A story paragraph's records: where it is held and the top-level block holding it. */
type LocatedSource = {
  source: Paragraph;
  container: readonly BlockContent[];
  top: number;
};

/**
 * Every paragraph a projection addresses or skips under `blocks`, with
 * whether it lies in a merged cell's skipped continuation, in document order.
 */
const visitSourceParagraphs = (
  blocks: readonly BlockContent[],
  visit: (
    source: Paragraph,
    container: readonly BlockContent[],
    continuation: boolean,
  ) => void,
  insideSkippedContinuation = false,
): void => {
  for (const block of blocks)
    visitBlockSources(block, blocks, visit, insideSkippedContinuation);
};

const visitBlockSources = (
  block: BlockContent,
  container: readonly BlockContent[],
  visit: Parameters<typeof visitSourceParagraphs>[1],
  insideSkippedContinuation: boolean,
): void => {
  if (block.type === "paragraph") {
    visit(block, container, insideSkippedContinuation);
    return;
  }
  if (block.type === "blockSdt" || block.type === "blockCustomXml") {
    visitSourceParagraphs(block.content, visit, insideSkippedContinuation);
    return;
  }
  if (block.type !== "table") return;
  const display = tableWithPhysicalColumns(block);
  if (display !== block) {
    const geometry = tableReviewGeometry(block);
    if (geometry !== undefined)
      for (const row of block.rows)
        for (const cell of row.cells)
          if (!geometry.holdsCell(cell))
            visitSourceParagraphs(cell.content, visit, true);
  }
  const rowSpans = calculateRowSpans(display);
  for (const [rowIndex, row] of display.rows.entries()) {
    let column = row.formatting?.gridBefore ?? 0;
    for (const cell of row.cells) {
      const skippedContinuation =
        isCellMergeContinuation(cell) &&
        (rowSpans.get(`${rowIndex}-${column}`)?.skip ?? false);
      visitSourceParagraphs(
        cell.content,
        visit,
        insideSkippedContinuation || skippedContinuation,
      );
      column += gridSpanInColumns(cell.formatting?.gridSpan);
    }
  }
};

/** The paragraphs of the text boxes a paragraph draws, those inside them included. */
const visitTextBoxSources = (
  paragraph: Paragraph,
  visit: (source: Paragraph, container: readonly BlockContent[]) => void,
): void => {
  visitInlineContentSlots(paragraph, ({ item }) => {
    if (item.type !== "run") return;
    for (const content of item.content)
      if (content.type === "shape" && content.shape.textBody !== undefined)
        visitSourceParagraphs(
          content.shape.textBody.content,
          (source, container) => {
            visit(source, container);
            visitTextBoxSources(source, visit);
          },
        );
  });
};

/** The source paragraphs of a run of story blocks. */
type StorySources = {
  located: Map<string, LocatedSource>;
  /** The paragraphs of the text boxes drawn in the run's paragraphs. */
  boxed: Map<string, LocatedSource>;
  /** Each block's source paragraph ids, from the run's first block. */
  idsByBlock: string[][];
  all: Paragraph[];
  continuation: Set<Paragraph>;
  /** Whether an id repeats in the run or is taken outside it. */
  repeated: boolean;
};

const collectSources = (
  content: readonly BlockContent[],
  start: number,
  end: number,
  takenElsewhere: (paraId: string) => boolean,
): StorySources => {
  const found: StorySources = {
    located: new Map(),
    boxed: new Map(),
    idsByBlock: [],
    all: [],
    continuation: new Set(),
    repeated: false,
  };
  const at: { top: number; ids: string[] } = { top: start, ids: [] };
  const visit = (
    source: Paragraph,
    container: readonly BlockContent[],
    continuation: boolean,
  ): void => {
    found.all.push(source);
    visitTextBoxSources(source, (boxed, boxContent) => {
      if (boxed.paraId !== undefined && !found.boxed.has(boxed.paraId))
        found.boxed.set(boxed.paraId, {
          source: boxed,
          container: boxContent,
          top: at.top,
        });
    });
    if (continuation) found.continuation.add(source);
    if (source.paraId === undefined) return;
    if (found.located.has(source.paraId) || takenElsewhere(source.paraId))
      found.repeated = true;
    found.located.set(source.paraId, { source, container, top: at.top });
    at.ids.push(source.paraId);
  };
  for (let top = start; top < end; top += 1) {
    at.top = top;
    at.ids = [];
    found.idsByBlock.push(at.ids);
    visitBlockSources(
      content[top] ?? panic("Missing story block"),
      content,
      visit,
      false,
    );
  }
  return found;
};

/** The comment ranges open as a walk goes, with a copy kept while they stay the same. */
class OpenComments {
  readonly ids: Set<number>;
  private kept: readonly number[];

  constructor(open: readonly number[]) {
    this.ids = new Set(open);
    this.kept = open;
  }

  /** The open ranges now, in their set's order. */
  get current(): readonly number[] {
    let same = this.kept.length === this.ids.size;
    let at = 0;
    for (const id of this.ids) {
      if (!same) break;
      same = this.kept[at] === id;
      at += 1;
    }
    if (!same) this.kept = [...this.ids];
    return this.kept;
  }
}

/** What projecting the paragraphs of one top-level node reads from its story. */
type BlockWalk = {
  facts: StoryProjectionFacts;
  open: OpenComments;
  /** The story's own blocks: a paragraph held there has no container of its own. */
  content: readonly BlockContent[];
  locate: (paraId: string) => LocatedSource | undefined;
  /** A text box paragraph's source, from the boxes drawn in the story's paragraphs. */
  locateBoxed: (paraId: string) => LocatedSource | undefined;
  /** Records a text box paragraph projected; false when one already was. */
  takeBoxed: (source: Paragraph) => boolean;
  markersOf: ParagraphCommentMarkers;
  /** Takes the paragraph a standalone text box was converted from; false when there is none. */
  claimTextBoxHost: () => boolean;
  /** Records the source a paragraph is projected from; false when one already was. */
  take: (source: Paragraph) => boolean;
  passComments: (paragraph: Paragraph) => void;
  positionedComments: ReturnType<typeof positionedCommentGaps>;
  inline: InlineProjectionCache | undefined;
  /** Whether paragraphs are aligned with their nodes only when first addressed. */
  deferInline: boolean;
};

const NO_OPEN_COMMENTS: ReadonlySet<number> = new Set();

/**
 * The refusal of a paragraph whose source the projection cannot align with
 * its node. Every inline item the document holds has a projection policy, so
 * such a paragraph is a projection out of step with the document.
 */
const inlineRefusal = (message: string): CanonicalSessionError =>
  new CanonicalSessionError({
    ground: INTERNAL,
    reason: "refused",
    message,
  });

/** Whether a paragraph's editor node shows a comment's mark or boundary. */
const showsComments = (paragraph: PMNode): boolean => {
  let shows = false;
  paragraph.descendants((node) => {
    if (
      node.type.name === COMMENT_RANGE_BOUNDARY_NODE_NAME ||
      node.marks.some((mark) => mark.type.name === "comment")
    )
      shows = true;
    return !shows;
  });
  return shows;
};

/**
 * A paragraph's text and gaps for a block walk. A walk that defers them
 * still refuses now what the paragraph's editor node alone refuses (an
 * inline construct canonical editing cannot place), and projects now a
 * paragraph comments run through or mark, in its source or its node, with
 * the ranges open at its start; any other paragraph's source is aligned
 * with its node when it is first addressed, as it would have been now.
 */
const walkInline = (
  args: CanonicalInlineProjectionArgs & {
    commentContext: CanonicalInlineCommentContext;
  },
  walk: Pick<BlockWalk, "inline" | "deferInline" | "markersOf">,
): Result<BlockParagraph["inline"], string> => {
  const project = (
    projected: CanonicalInlineProjectionArgs,
  ): Result<ParagraphInline, string> => {
    const inline =
      walk.inline === undefined
        ? projectCanonicalInline(projected)
        : walk.inline.project(projected);
    return inline.isOk()
      ? Result.ok(inline.value)
      : Result.err(inline.error.message);
  };
  if (
    !walk.deferInline ||
    args.commentContext.openIds.size > 0 ||
    walk.markersOf(args.source).length > 0 ||
    showsComments(args.paragraph)
  ) {
    const inline = project(args);
    if (inline.isErr()) return inline;
    return Result.ok(() => inline);
  }
  const native = canonicalNativeCells(args.paragraph);
  if (native.isErr()) return Result.err(native.error.message);
  // No range is open at its start, and the set the walk passes on changes.
  const deferred = {
    ...args,
    commentContext: { ...args.commentContext, openIds: NO_OPEN_COMMENTS },
  };
  let inline: Result<ParagraphInline, string> | undefined;
  return Result.ok(() => (inline ??= project(deferred)));
};

type TextBoxProjectionOptions = {
  box: PMNode;
  /** The box node's offset from the top-level node's start. */
  offset: number;
  walk: BlockWalk;
  paragraphs: BlockParagraph[];
};

/**
 * The paragraphs of a text box's editor node, addressed as its story's
 * paragraphs. A paragraph the session cannot place in the box's source (one
 * the conversion drew without it) gets no address, so input there refuses
 * and the box keeps its source as it was.
 */
const projectTextBoxParagraphs = ({
  box,
  offset,
  walk,
  paragraphs,
}: TextBoxProjectionOptions): void => {
  // Comment ranges do not run between a story and its text boxes.
  const open = new OpenComments([]);
  const commentContext = {
    rangedIds: walk.facts.rangedIds,
    pointIds: walk.facts.pointIds,
    openIds: open.ids,
  };
  box.descendants((node, childOffset) => {
    if (node.type.name !== "paragraph") return true;
    const paraId = node.attrs["paraId"];
    const located =
      typeof paraId === "string" ? walk.locateBoxed(paraId) : undefined;
    if (
      typeof paraId !== "string" ||
      located === undefined ||
      !walk.takeBoxed(located.source)
    )
      return false;
    const inline = walkInline(
      {
        source: located.source,
        paragraph: node,
        pairedBookmarkIds: walk.facts.pairedBookmarkIds,
        commentContext,
      },
      walk,
    );
    if (inline.isOk())
      paragraphs.push({
        blockId: paraId,
        sourceBlock: located.top,
        container: located.container,
        offset: offset + 1 + childOffset + 1,
        inline: inline.value,
        node,
        source: located.source,
      });
    passCommentMarkers(walk.markersOf(located.source), open);
    return false;
  });
};

/**
 * The paragraphs of the top-level node at `displayBlock`, each start from the
 * node's own, and whether each came from the story block at that index.
 */
const projectBlock = (
  top: PMNode,
  displayBlock: number,
  walk: BlockWalk,
): Result<
  { paragraphs: BlockParagraph[]; local: boolean },
  CanonicalSessionError
> => {
  const paragraphs: BlockParagraph[] = [];
  let local = true;
  let failure: CanonicalSessionError | undefined;
  const commentContext = {
    rangedIds: walk.facts.rangedIds,
    pointIds: walk.facts.pointIds,
    openIds: walk.open.ids,
  };
  const visit = (
    node: PMNode,
    offset: number,
    parent: PMNode | null,
  ): boolean => {
    if (failure !== undefined) return false;
    // A text box's paragraphs are a story of their own, drawn in a paragraph
    // of this one: they are addressed through this story, as operations name
    // them, with comment ranges of their own.
    if (node.type.name === "textBox") {
      if (
        node.attrs["_docxPlacement"] === "standalone" &&
        node.attrs["_docxHostParagraph"] != null &&
        !walk.claimTextBoxHost()
      )
        failure = structureRefusal();
      else projectTextBoxParagraphs({ box: node, offset, walk, paragraphs });
      return false;
    }
    // A range opened between blocks covers the paragraphs after it.
    if (node.type.name === "blockCommentRangeBoundary") {
      const { marker } = expectCommentRangeBoundaryAttrs(node);
      if (marker.type === "commentRangeStart") walk.open.ids.add(marker.id);
      else walk.open.ids.delete(marker.id);
      return false;
    }
    if (node.type.name !== "paragraph") return true;
    // A row's w:gridBefore and w:gridAfter render as filler cells whose empty
    // paragraph has no source; there is nothing in them to edit.
    if (parent?.attrs["_omittedGridSlot"] != null) return false;
    // A content control or custom XML element the source leaves empty shows
    // a filler paragraph with no source: the block stays as the source wrote
    // it, and there is nothing in it to edit.
    if (
      (parent?.type.name === "blockSdt" ||
        parent?.type.name === "blockCustomXml") &&
      parent.attrs["_originallyEmpty"] === true
    )
      return false;
    const paraId = node.attrs["paraId"];
    const located =
      typeof paraId === "string" ? walk.locate(paraId) : undefined;
    if (typeof paraId !== "string" || located === undefined) {
      failure = structureRefusal();
      return false;
    }
    const { source, container } = located;
    if (!walk.take(source)) {
      failure = structureRefusal();
      return false;
    }
    if (located.top !== displayBlock) local = false;
    passCommentMarkers(walk.positionedComments.before.get(source), walk.open);
    const inline = walkInline(
      {
        source,
        paragraph: node,
        pairedBookmarkIds: walk.facts.pairedBookmarkIds,
        commentContext,
      },
      walk,
    );
    if (inline.isErr()) {
      failure = inlineRefusal(inline.error);
      return false;
    }
    paragraphs.push({
      blockId: paraId,
      sourceBlock: located.top,
      container: container === walk.content ? undefined : container,
      offset: offset + 1,
      inline: inline.value,
      node,
      source,
    });
    walk.passComments(source);
    passCommentMarkers(walk.positionedComments.after.get(source), walk.open);
    return false;
  };
  if (visit(top, 0, null) && top.content.size > 0)
    top.descendants((node, offset, parent) => visit(node, offset + 1, parent));
  if (failure !== undefined) return Result.err(failure);
  return Result.ok({ paragraphs, local });
};

type StoryWalkOptions = {
  doc: PMNode;
  content: readonly BlockContent[];
  story: OpStory;
  markersOf: ParagraphCommentMarkers;
  inline: InlineProjectionCache | undefined;
  /** Whether a walk of every block aligns each paragraph only when it is first addressed. */
  deferInline: boolean;
};

const passCommentMarkers = (
  markers: ReturnType<ParagraphCommentMarkers> | undefined,
  open: OpenComments,
): void => {
  for (const item of markers ?? []) {
    if (item.type === "commentRangeStart") open.ids.add(item.id);
    if (item.type === "commentRangeEnd") open.ids.delete(item.id);
  }
};

/** Opens and closes the ranges a paragraph's markers start and end. */
const commentPasser =
  (markersOf: ParagraphCommentMarkers, open: OpenComments) =>
  (paragraph: Paragraph): void =>
    passCommentMarkers(markersOf(paragraph), open);

/** Every paragraph's address, walking every top-level node. */
const projectEveryBlock = ({
  doc,
  content,
  story,
  markersOf,
  inline,
  deferInline,
}: StoryWalkOptions): Result<CanonicalProjection, CanonicalSessionError> => {
  const pairedBookmarkIds = collectPairedBookmarkIds(content);
  const rangedIds = new Set<number>();
  const referencedIds = new Set<number>();
  const commentWalk = {
    markersOf,
    visit(item: { type: string; id: number }) {
      if (item.type === "commentRangeStart") rangedIds.add(item.id);
      if (item.type === "commentReference") referencedIds.add(item.id);
    },
  };
  visitCommentMarkerItems(content, commentWalk);
  // The text boxes drawn in the story hold comments of their own.
  visitSourceParagraphs(content, (source) =>
    visitTextBoxSources(source, (boxed) =>
      visitCommentMarkerItems([boxed], commentWalk),
    ),
  );
  const facts: StoryProjectionFacts = {
    pairedBookmarkIds,
    rangedIds,
    pointIds: new Set([...referencedIds].filter((id) => !rangedIds.has(id))),
  };
  const open = new OpenComments([]);
  const passComments = commentPasser(markersOf, open);
  const aligned = doc.childCount === content.length;
  const found = collectSources(content, 0, content.length, () => false);
  let reusable = aligned && !found.repeated;
  const sources = found.located;
  const allSources = new Set(found.all);
  const continuationSources = found.continuation;
  const idsByBlock = found.idsByBlock;
  const projectedSources = new Set<Paragraph>();
  const projectedBoxed = new Set<Paragraph>();
  // A paragraph holding only text boxes projects as the boxes alone; the first
  // box of its group stands where the paragraph was.
  const orderedSources = [...allSources];
  const sourceOrder = new Map(
    orderedSources.map((source, index) => [source, index]),
  );
  const textBoxHosts = new Set<Paragraph>();
  const positionedComments = positionedCommentGaps(
    content,
    continuationSources,
  );
  let nextSource = 0;
  const walk: BlockWalk = {
    facts,
    open,
    content,
    locate: (paraId) => sources.get(paraId),
    locateBoxed: (paraId) => found.boxed.get(paraId),
    takeBoxed: (source) => {
      if (projectedBoxed.has(source)) return false;
      projectedBoxed.add(source);
      return true;
    },
    markersOf,
    claimTextBoxHost: () => {
      // The host is found by the story's paragraph order, across blocks.
      reusable = false;
      let index = nextSource;
      while (
        index < orderedSources.length &&
        continuationSources.has(orderedSources[index] ?? panic("No source"))
      )
        index += 1;
      const host = orderedSources[index];
      if (host === undefined || !holdsTextBox(host)) return false;
      textBoxHosts.add(host);
      nextSource = index + 1;
      // The host carries no address, but a range it opens or closes still
      // covers the paragraphs after it.
      passCommentMarkers(positionedComments.before.get(host), open);
      passComments(host);
      passCommentMarkers(positionedComments.after.get(host), open);
      return true;
    },
    take: (source) => {
      if (projectedSources.has(source)) return false;
      projectedSources.add(source);
      nextSource = (sourceOrder.get(source) ?? panic("Unordered source")) + 1;
      return true;
    },
    passComments,
    positionedComments,
    inline,
    deferInline,
  };
  const blocks: ProjectedBlock[] = [];
  for (let index = 0; index < doc.childCount; index += 1) {
    const node = doc.child(index);
    const openBefore = open.current;
    const projected = projectBlock(node, index, walk);
    if (projected.isErr()) return projected;
    if (!projected.value.local) reusable = false;
    blocks.push({
      node,
      source: aligned ? content[index] : undefined,
      paragraphs: projected.value.paragraphs,
      sourceIds: aligned ? (idsByBlock[index] ?? []) : [],
      openBefore,
      openAfter: open.current,
    });
  }
  if (
    projectedSources.size + continuationSources.size + textBoxHosts.size !==
      allSources.size ||
    [...projectedSources].some(
      (source) => continuationSources.has(source) || textBoxHosts.has(source),
    ) ||
    [...textBoxHosts].some((source) => continuationSources.has(source))
  ) {
    return refuse("The projection changed paragraph structure.", INTERNAL);
  }
  return Result.ok(
    new CanonicalProjection({
      doc,
      story,
      content,
      blocks,
      index: ParagraphIdIndex.of(blocks),
      facts,
      reusable,
    }),
  );
};

/**
 * The projection keeping every top-level block of `previous` an edit left:
 * the run of blocks from the start and the run to the end whose story block
 * and converted node are both the ones `previous` walked. Only the blocks
 * between are walked, from the comment ranges open where they start. Nothing
 * when the kept blocks would read other story facts than they did, or the
 * walked ones reach outside themselves; the story is then walked in full.
 */
const projectChangedBlocks = (
  previous: CanonicalProjection,
  { doc, content, story, markersOf, inline }: StoryWalkOptions,
): CanonicalProjection | undefined => {
  if (!previous.reusable || !sameStory(previous.story, story)) return undefined;
  const before = previous.blocks;
  const count = content.length;
  if (doc.childCount !== count) return undefined;
  const unchanged = (block: ProjectedBlock | undefined, at: number): boolean =>
    block !== undefined &&
    block.source === content[at] &&
    block.node === doc.child(at);
  let start = 0;
  while (
    start < count &&
    start < before.length &&
    unchanged(before[start], start)
  )
    start += 1;
  let after = 0;
  while (
    after < count - start &&
    after < before.length - start &&
    unchanged(before[before.length - 1 - after], count - 1 - after)
  )
    after += 1;
  const end = before.length - after;
  const newEnd = count - after;
  // The bookmarks paired and the comments ranged across the story stay the
  // same when the walked blocks contribute what the ones they replace did.
  if (
    !sameIdOrder(
      storyFactContributions(previous.content.slice(start, end), markersOf),
      storyFactContributions(content.slice(start, newEnd), markersOf),
    )
  )
    return undefined;
  const removed = new Set<string>();
  for (let index = start; index < end; index += 1)
    for (const id of before[index]?.sourceIds ?? []) removed.add(id);
  const found = collectSources(
    content,
    start,
    newEnd,
    (paraId) =>
      previous.index.get(paraId) !== undefined && !removed.has(paraId),
  );
  if (found.repeated) return undefined;
  const sources = found.located;
  const continuationSources = found.continuation;
  const open = new OpenComments(before[start - 1]?.openAfter ?? []);
  const projectedSources = new Set<Paragraph>();
  const projectedBoxed = new Set<Paragraph>();
  const walk: BlockWalk = {
    facts: previous.facts,
    open,
    content,
    locate: (paraId) => sources.get(paraId),
    locateBoxed: (paraId) => found.boxed.get(paraId),
    takeBoxed: (source) => {
      if (projectedBoxed.has(source)) return false;
      projectedBoxed.add(source);
      return true;
    },
    markersOf,
    claimTextBoxHost: () => false,
    take: (source) => {
      if (projectedSources.has(source)) return false;
      projectedSources.add(source);
      return true;
    },
    passComments: commentPasser(markersOf, open),
    positionedComments: positionedCommentGaps(
      content.slice(start, newEnd),
      continuationSources,
    ),
    inline,
    // The blocks an edit changed are aligned as it commits.
    deferInline: false,
  };
  const window: ProjectedBlock[] = [];
  for (let index = start; index < newEnd; index += 1) {
    const node = doc.child(index);
    const openBefore = open.current;
    const projected = projectBlock(node, index, walk);
    if (projected.isErr() || !projected.value.local) return undefined;
    window.push({
      node,
      source: content[index],
      paragraphs: projected.value.paragraphs,
      sourceIds: found.idsByBlock[index - start] ?? [],
      openBefore,
      openAfter: open.current,
    });
  }
  if (
    projectedSources.size + continuationSources.size !== found.all.length ||
    [...projectedSources].some((source) => continuationSources.has(source))
  )
    return undefined;
  const following = before[end];
  if (
    following !== undefined &&
    !sameIdOrder(open.current, following.openBefore)
  )
    return undefined;
  const blocks = [...before.slice(0, start), ...window, ...before.slice(end)];
  return new CanonicalProjection({
    doc,
    story,
    content,
    blocks,
    index: previous.index.replaced({ start, end, removed, window, blocks }),
    facts: previous.facts,
    reusable: true,
  });
};

const project = ({
  document,
  styles,
  story = OP_STORIES.MAIN,
  caches,
  previous,
  deferInline,
}: ProjectStoryOptions): Result<CanonicalProjection, CanonicalSessionError> => {
  const body = findStoryBody(document, story);
  if (!body) return refuse("The canonical story no longer exists.", STALE);
  const currentStyles = Object.hasOwn(document.package, "styles")
    ? document.package.styles
    : styles;
  const options = {
    ...storyConversionOptions({
      overrideTableStyleFontSizeAndJustification:
        document.package.settings?.overrideTableStyleFontSizeAndJustification,
      styles: currentStyles,
      theme: document.package.theme,
      numbering: document.package.numbering,
    }),
    tableReviewGeometry: "physical" as const,
  };
  const converted = Result.try({
    try: () => {
      if (story === OP_STORIES.MAIN)
        return toProseDoc(
          document,
          caches === undefined
            ? options
            : { ...options, blockCache: caches.blocks },
        );
      if (story.kind === "header" || story.kind === "footer")
        return headerFooterToProseDoc(body.content, options);
      return footnoteToProseDoc(body.content, options);
    },
    catch: (cause) =>
      new CanonicalSessionError({
        ground: INTERNAL,
        reason: "refused",
        message: `Canonical projection failed: ${cause instanceof Error ? cause.message : String(cause)}`,
      }),
  });
  if (converted.isErr()) return converted;
  const walk: StoryWalkOptions = {
    doc: converted.value,
    content: body.content,
    story,
    markersOf: caches?.comments.read ?? paragraphCommentMarkers,
    inline: caches?.inline,
    // A projection after an edit aligns every paragraph it walks, so a
    // commit is refused when its result does not align.
    deferInline: deferInline === true && previous === undefined,
  };
  const kept =
    previous === undefined ? undefined : projectChangedBlocks(previous, walk);
  const result = kept === undefined ? projectEveryBlock(walk) : Result.ok(kept);
  if (result.isOk() && !markupViewSources.has(result.value.doc))
    markupViewSources.set(result.value.doc, {
      document,
      story,
      options,
    });
  return result;
};

const intentStory = (intent: EditorIntent): OpStory => {
  switch (intent.type) {
    case "setHyperlink":
    case "removeHyperlink":
    case "insertHyperlink":
    case "replaceFragment":
    case "pasteBlocks":
    case "replaceText":
    case "formatRun":
    case "insertAtom":
      return intent.from.story;
    case "moveFragment":
    case "moveBlocks":
      return intent.target.story;
    case "generateTOC":
    case "splitParagraph":
    case "formatParagraph":
      return intent.at.story;
    case "setList": {
      const first = intent.items.at(0);
      return first?.at.story ?? panic("A list intent requires a paragraph.");
    }
    case "joinParagraphs":
    case "insertParagraphs":
    case "deleteParagraphs":
      return intent.story;
    case "table":
    case "tableRow":
    case "tableBlock":
      return intent.operation.story;
    default: {
      const unreachable: never = intent;
      return unreachable;
    }
  }
};

/** Input intent, never projection-step adjacency, determines the journal partition. */
export type CanonicalInputSemantic =
  | "typing"
  | "deleteBackward"
  | "deleteForward"
  | "paste"
  | "composition"
  | "replacement"
  | "structure";

/**
 * Input whose text a person put in with it. Every other edit is a command's or
 * a host's, who is told of a refusal and decides whether to repeat the edit.
 */
const TYPED_SEMANTICS: ReadonlySet<CanonicalInputSemantic> = new Set([
  "typing",
  "composition",
  "paste",
]);

const UNDO_GROUP_WINDOW_MS = 500;

const samePosition = (left: TextPosition, right: TextPosition): boolean =>
  sameStory(left.story, right.story) &&
  left.blockId === right.blockId &&
  left.offset === right.offset &&
  (left.zeroWidthBefore ?? 0) === (right.zeroWidthBefore ?? 0);

const sameSelection = (
  left: CanonicalSelection,
  right: CanonicalSelection,
): boolean =>
  left.type === right.type &&
  samePosition(left.anchor, right.anchor) &&
  samePosition(left.head, right.head);

type AppliedJournalEntry = {
  type: "applied";
  inverse: readonly DocumentOp[];
  preSelection: CanonicalSelection;
  postSelection: CanonicalSelection;
  preDocument: Document;
  postDocument: Document;
  version: number;
  origin: "input";
  semantic: CanonicalInputSemantic;
  grouping: "run" | "isolated" | "compositionCorrection";
  time: number;
  boundary: number;
};

type AppliedJournalGroup = {
  entries: AppliedJournalEntry[];
  undo:
    { type: "entries" } | { type: "replayed"; inverse: readonly DocumentOp[] };
  preSelection: CanonicalSelection;
  postSelection: CanonicalSelection;
  /**
   * Rebased over a remote edit: its entries' documents no longer hold what
   * the step restores, so they are not a property source.
   */
  rebased?: true;
};

/** The ops that undo `group`, applied to the document it left. */
const undoOpsOf = (group: AppliedJournalGroup): readonly DocumentOp[] =>
  group.undo.type === "replayed"
    ? group.undo.inverse
    : group.entries.toReversed().flatMap((entry) => entry.inverse);

/** The facts that decide whether an input joins the open undo step. */
type JournalGroupingKey = Pick<
  AppliedJournalEntry,
  | "semantic"
  | "grouping"
  | "time"
  | "boundary"
  | "preSelection"
  | "postSelection"
>;

const continuesGroup = (
  previous: AppliedJournalEntry,
  next: JournalGroupingKey,
): boolean => {
  switch (next.semantic) {
    case "typing":
    case "deleteBackward":
    case "deleteForward":
      return (
        previous.grouping === "run" &&
        next.grouping === "run" &&
        previous.semantic === next.semantic &&
        previous.boundary === next.boundary &&
        next.time >= previous.time &&
        next.time - previous.time <= UNDO_GROUP_WINDOW_MS &&
        sameSelection(previous.postSelection, next.preSelection) &&
        samePosition(next.preSelection.anchor, next.preSelection.head)
      );
    case "composition":
      // A late native final may correct a committed composition. New IME
      // gestures and history/selection changes advance the grouping boundary.
      return (
        next.grouping === "compositionCorrection" &&
        previous.semantic === "composition" &&
        previous.boundary === next.boundary &&
        sameSelection(previous.postSelection, next.preSelection)
      );
    case "paste":
    case "replacement":
    case "structure":
      return false;
    default: {
      const unreachable: never = next.semantic;
      return panic(`Unknown canonical input semantic ${unreachable}`);
    }
  }
};

type UndoneJournalEntry = {
  type: "undone";
  group: AppliedJournalGroup;
  redoOps: readonly DocumentOp[];
};

/**
 * A commit's operations, as another actor applies them: batches folded in
 * turn, each settling at its own end. A document is the fold of its settled
 * batches, so batches applied in turn are never joined into one list.
 */
export type CanonicalBatches = readonly (readonly DocumentOp[])[];

export type CanonicalCommit = {
  transaction: Transaction;
  /** The batches the commit applies, as another actor would apply them. */
  batches: CanonicalBatches;
  document: Document;
  projection: CanonicalProjection;
  bodyProjection: CanonicalProjection;
  selection: CanonicalSelection;
  touched: TouchedBlocks;
  version: number;
  origin: CanonicalOrigin;
  /** What publishing does to the session's undo history. */
  history: CanonicalHistoryEffect;
  /** Revisions a content control lock held back; they stay pending. */
  lockHeld?: readonly number[];
  /** Publish only after every projection/plugin transaction has been accepted. */
  publish: () => Result<void, CanonicalSessionError>;
};

type ProjectionAuthorization = {
  session: CanonicalSession;
  version: number;
  doc: PMNode;
};
const authorizedProjections = new WeakMap<
  Transaction,
  ProjectionAuthorization
>();

const canonicalProjectionAuthorization = (
  transaction: Transaction,
  session: CanonicalSession,
): ProjectionAuthorization | undefined => {
  const authorization = authorizedProjections.get(transaction);
  if (
    authorization?.session === session &&
    authorization.version === session.version &&
    transaction.doc.eq(authorization.doc)
  )
    return authorization;
  return undefined;
};

/** Metadata is descriptive; transaction identity and session version authorize mutations. */
export const isCanonicalProjectionTransaction = (
  transaction: Transaction,
  session: CanonicalSession,
): boolean =>
  canonicalProjectionAuthorization(transaction, session) !== undefined;

type PublishCanonicalProjectionOptions = {
  state: EditorState;
  commit: CanonicalCommit;
  session: CanonicalSession;
};

/** A node's shape without its text, for a refusal that names a change. */
const nodeShapeOf = (node: PMNode): string =>
  JSON.stringify({
    type: node.type.name,
    attrs: node.attrs,
    children: node.content.content.map((child) => ({
      type: child.type.name,
      marks: child.marks.map((mark) => mark.toJSON()),
    })),
  });

/**
 * Where an appended transaction moved the published document off the
 * projection: the innermost node holding the first difference, by its type,
 * attributes and children's marks, so the refusal carries no document text.
 */
const projectionChangeOf = (projected: PMNode, published: PMNode): string => {
  const at = projected.content.findDiffStart(published.content);
  if (at === null) return "a plugin appended a document change";
  const expected = projected.resolve(Math.min(at, projected.content.size));
  const actual = published.resolve(Math.min(at, published.content.size));
  return `a plugin changed the ${expected.parent.type.name} in body block ${expected.index(0)} from ${nodeShapeOf(expected.parent)} to ${nodeShapeOf(actual.parent)}`;
};

/** The model publishes only after PM and every plugin accept its exact projection. */
export const publishCanonicalProjection = ({
  state,
  commit,
  session,
}: PublishCanonicalProjectionOptions):
  | Err<never, CanonicalSessionError>
  | Ok<
      {
        state: EditorState;
        transactions: readonly Transaction[];
      },
      never
    > => {
  const authorization = canonicalProjectionAuthorization(
    commit.transaction,
    session,
  );
  if (authorization === undefined)
    return refuse("The staged canonical projection is unauthorized.", INTERNAL);
  const applied = Result.try({
    try: () => state.applyTransaction(commit.transaction),
    catch: (cause) =>
      new CanonicalSessionError({
        ground: INTERNAL,
        reason: "refused",
        message: `Canonical plugin staging failed: ${cause instanceof Error ? cause.message : String(cause)}`,
      }),
  });
  if (applied.isErr()) return applied;
  const staged = applied.value;
  if (!staged.transactions.includes(commit.transaction))
    return refuse(
      "A plugin refused or changed the canonical projection: a plugin filtered the projection transaction.",
      HOST_TRANSACTION,
    );
  if (
    !staged.state.doc.eq(commit.projection.doc) ||
    staged.transactions.some(
      (transaction) =>
        transaction.docChanged &&
        !isCanonicalProjectionTransaction(transaction, session),
    )
  )
    return refuse(
      `A plugin refused or changed the canonical projection: ${projectionChangeOf(commit.projection.doc, staged.state.doc)}.`,
      HOST_TRANSACTION,
    );
  const published = commit.publish();
  if (published.isErr()) return published;
  const source = markupViewSources.get(authorization.doc);
  markupViewStateSources.set(staged.state, {
    ...source,
    document: commit.document,
    story: commit.projection.story,
  });
  return Result.ok(staged);
};

/**
 * How a session admits its own changes against content-control locks: as
 * edits, or, for the session a comparison writes, as a comparison
 * (`CANONICAL_ADMISSION`).
 */
export type CanonicalSessionAdmission =
  typeof CANONICAL_ADMISSION.edit | typeof CANONICAL_ADMISSION.comparison;

type StageOptions = {
  typing?: CanonicalTyping;
  /** Whether a person typed, composed or pasted what the batches put in. */
  typed?: boolean;
  /** Defaults to an edit. */
  admission?: CanonicalAdmission;
  state: EditorState;
  batches: CanonicalBatches;
  selection: CanonicalSelection;
  origin: CanonicalOrigin;
  history: CanonicalHistoryEffect;
  propertySourceDocument?: Document;
  stagedApplied?: AppliedDocumentOp;
  story?: OpStory;
  previousProjection?: CanonicalProjection;
  /**
   * `shown` is the selection the published projection holds, read back from
   * it, so history restores exactly what this publish showed.
   */
  onPublish: (
    inverse: readonly DocumentOp[],
    version: number,
    shown: CanonicalSelection,
  ) => void;
  /**
   * A remote commit's batches as the client named them, one per batch; a
   * local commit mints a fresh id for each, and its batches are edits.
   */
  remote?: readonly Pick<CanonicalBatch, "opId" | "kind">[];
};

type JournalledOpsOptions = {
  state: EditorState;
  batches: CanonicalBatches;
  postSelection: CanonicalSelection;
  stagedApplied?: AppliedDocumentOp;
  semantic?: CanonicalInputSemantic;
  admission?: CanonicalAdmission;
};

type StageableOperation = InsertBlocksOp | InsertContentOp | InsertTextOp;
type OperationEffect = Pick<AppliedDocumentOp, "inverse" | "touched"> & {
  document?: never;
};

type VerifiedOperation = {
  readonly document: ReadonlyDocument;
  readonly revisions: readonly number[];
  readonly folded: readonly number[];
};

type CanonicalSessionSeedOptions = {
  document: Document;
  projection: CanonicalProjection;
  styles: DeepReadonly<StyleDefinitions> | null | undefined;
  sourceBlocks: BlockRestores;
  /** Stories the session reads in its own spelling, given back as read while unedited. */
  sourceRestores?: readonly CanonicalSourceRestore[];
  /** A fork patches the same package and starts with the source's unsaved edits. */
  saveSource?: CanonicalSession | undefined;
  caches: StoryProjectionCaches;
  idLease?: IdLease | undefined;
  newOpId?: (() => string) | undefined;
  mutationOps?: CanonicalMutationOps | null | undefined;
  lockAdmission?: CanonicalSessionAdmission | undefined;
};

/** How a session is created. */
export type CanonicalSessionOptions = {
  /**
   * The ids this author may mint, when several authors edit the document:
   * every new paragraph, revision, content-control and comment id comes from
   * it, and an edit introducing any other new id is refused. Without one the
   * session mints the lowest free ids.
   */
  idLease?: IdLease;
  /**
   * Mints the id of each local commit in the committed-batch feed. It must
   * never repeat for one author, across reloads too: an authority answers a
   * repeated id with its first outcome. Defaults to a random UUID.
   */
  newOpId?: () => string;
  mutationOps?: CanonicalMutationOps | null | undefined;
  /**
   * How the session's changes meet content-control locks. Defaults to an
   * edit; only the session a comparison writes is opened as a comparison.
   */
  lockAdmission?: CanonicalSessionAdmission;
};

type CanonicalReplaceTextInput = {
  from: number;
  to: number;
  text: string;
  story?: OpStory;
  time?: number;
} & (
  | { semantic: "composition"; compositionPhase?: "correction" }
  | {
      semantic?: Exclude<CanonicalInputSemantic, "composition">;
      compositionPhase?: never;
    }
);

type CachedStoryProjection = {
  content: NonNullable<ReturnType<typeof findStoryBody>>["content"];
  styles: Document["package"]["styles"];
  theme: Document["package"]["theme"];
  projection: CanonicalProjection;
};

/** A header, footer, footnote or endnote: a story with its own editor. */
export type CanonicalSecondaryStory = Exclude<OpStory, typeof OP_STORIES.MAIN>;

const storyProjectionKey = (story: CanonicalSecondaryStory): string => {
  switch (story.kind) {
    case "header":
    case "footer":
      return `${story.kind}:${story.rId}`;
    case "footnote":
    case "endnote":
      return `${story.kind}:${story.id}`;
    default: {
      const unreachable: never = story;
      return panic(`Unknown canonical story ${unreachable}`);
    }
  }
};

type CanonicalSaveBaseline = {
  sourceBlocks: BlockRestores;
  version: number;
  blockIds: readonly string[];
  buffer: ArrayBuffer;
  /** The saved package's buffer and source captures, without its model. */
  document: Document;
  /** The session's headers and footers the saved package was written from. */
  headerFooters: CanonicalSaveHeaderFooters;
};
type PendingSaveBaseline = {
  version: number;
  blockIds: readonly string[] | undefined;
  headerFooters: CanonicalSaveHeaderFooters;
  touched: Set<string>;
  structure: CanonicalSaveSnapshot["structure"];
};

const headerFootersOf = ({
  package: { headers, footers },
}: Document): CanonicalSaveHeaderFooters => ({ headers, footers });

const sameStoryParts = (left: ReadonlyDocument, right: ReadonlyDocument) =>
  (["headers", "footers"] as const).every(
    (kind) =>
      canonicalJson([...(left.package[kind]?.keys() ?? [])].toSorted()) ===
      canonicalJson([...(right.package[kind]?.keys() ?? [])].toSorted()),
  );

/**
 * What a save baseline keeps of the parsed saved package: its buffer, the
 * capture of its body, and its headers and footers with their verbatim
 * sources. The body content itself is not kept.
 */
const saveBaselineOf = (saved: Document, buffer: ArrayBuffer): Document => {
  const baseline: Document = {
    originalBuffer: buffer,
    package: {
      readerCaptures: readerCapturesIn(saved),
      document: { ...saved.package.document, content: [] },
      ...(saved.package.headers === undefined
        ? {}
        : { headers: saved.package.headers }),
      ...(saved.package.footers === undefined
        ? {}
        : { footers: saved.package.footers }),
    },
  };
  copyHeaderFooterBaselineHandles(baseline, saved);
  return baseline;
};

/** A note paragraph and the content of the note that holds it. */
type NoteParagraph = {
  paragraph: Paragraph;
  note: readonly BlockContent[];
};

/** Every note paragraph of `document`, in its text boxes too, by its id's key. */
const noteParagraphsOf = (document: Document): Map<string, NoteParagraph> => {
  const paragraphs = new Map<string, NoteParagraph>();
  const notes = [
    ...(document.package.footnotes ?? []).map(({ id, content }) => ({
      story: { kind: "footnote" as const, id },
      content,
    })),
    ...(document.package.endnotes ?? []).map(({ id, content }) => ({
      story: { kind: "endnote" as const, id },
      content,
    })),
  ];
  for (const { story, content } of notes)
    for (const { paragraph } of paragraphsThroughTextBoxes(document, story))
      if (paragraph.paraId !== undefined)
        paragraphs.set(paragraph.paraId.toUpperCase(), {
          paragraph,
          note: content,
        });
  return paragraphs;
};

/** Every paragraph of `document`, in every story and text box, by its id's key. */
const storyParagraphsOf = (document: Document): Map<string, Paragraph> => {
  const paragraphs = new Map<string, Paragraph>();
  for (const story of documentStories(document))
    for (const { paragraph } of paragraphsThroughTextBoxes(document, story))
      if (paragraph.paraId !== undefined)
        paragraphs.set(paragraph.paraId.toUpperCase(), paragraph);
  return paragraphs;
};

/** Immutable model authority with a journal staged independently of the PM view. */
class CanonicalSession {
  private currentDocument: Document;
  readonly #protected: boolean;
  get isProtected(): boolean {
    return this.#protected;
  }
  private currentProjection: CanonicalProjection;
  private readonly sourceBlockIds: ReadonlySet<string>;
  private currentVersion = 0;
  private saveTouched: Set<string>;
  /** Every paragraph an edit touched since the session opened, undo and redo included. */
  private readonly touchedSinceOpen: Set<string>;
  /** The document as the session opened it, which note parts are written against. */
  private readonly openedDocument: Document;
  /** The session's changes to controls bound to a store. */
  private readonly boundControls: BoundControlJournal;
  private saveStructure: CanonicalSaveSnapshot["structure"];
  /**
   * The package a save wrote, parsed, once it is the baseline later saves
   * patch against: `saveTouched` and `saveStructure` then count from its
   * version. Holding only the latest releases every earlier one.
   */
  private saveBaseline: CanonicalSaveBaseline | null;
  /** Only a snapshot knows which editor-only closing paragraphs reached the package. */
  private capturedIds:
    Pick<CanonicalSaveBaseline, "version" | "blockIds"> | undefined;
  /** A save whose package is being read to become the baseline. */
  private pendingSaveBaseline: PendingSaveBaseline | null = null;
  private mutationOps: CanonicalMutationOps | null;
  private intentIdAllocator: ReturnType<
    CanonicalMutationOps["createEditorIntentIdAllocator"]
  > | null = null;

  hasMutationOps(): boolean {
    return this.mutationOps !== null;
  }

  attachMutationOps(ops: CanonicalMutationOps): void {
    this.mutationOps = ops;
  }

  private requireMutationOps(): CanonicalMutationOps {
    if (this.mutationOps === null) {
      return panic(
        "CanonicalSession mutation ops were used before they were attached.",
      );
    }
    return this.mutationOps;
  }

  private allocateIntentIds(
    ...args: Parameters<
      ReturnType<CanonicalMutationOps["createEditorIntentIdAllocator"]>
    >
  ) {
    if (this.intentIdAllocator === null) {
      this.intentIdAllocator =
        this.requireMutationOps().createEditorIntentIdAllocator();
    }
    return this.intentIdAllocator(...args);
  }
  private mode: CanonicalSessionMode = { type: "editing" };
  private readonly allocatedBlockIds = new Set<string>();
  private nextBlockId = 1;
  private leased: CanonicalIdLease | undefined;
  private readonly sourceOwners = new Map<string, Paragraph>();
  private readonly storyProjections = new Map<string, CachedStoryProjection>();
  private currentSelection: CanonicalSelection | null = null;
  /**
   * The selection the editor of each header, footer or note last showed,
   * keyed by story. Its editor records it whenever it changes, an edit in the
   * story commits it, and every peer's edit moves it with the text, as the
   * body's selection moves.
   */
  private readonly storySelections = new Map<string, CanonicalSelection>();
  private readonly applied: AppliedJournalGroup[] = [];
  private groupingBoundary = 0;
  private lifecycle: { type: "committed" } | { type: "composing" } = {
    type: "committed",
  };
  private readonly undone: UndoneJournalEntry[] = [];
  private readonly historyDropListeners = new Set<
    (drop: CanonicalHistoryDrop) => void
  >();
  private readonly committedListeners = new Set<
    (batch: CanonicalCommittedBatch) => void
  >();
  private readonly newOpId: () => string;
  private readonly styles: DeepReadonly<StyleDefinitions> | null | undefined;
  private readonly sourceBlocks: BlockRestores;
  private readonly sourceRestores: readonly CanonicalSourceRestore[];
  /**
   * The ids of the paragraphs the session added to the stories it read in its
   * own form (a story's closing paragraph), which no package names: a reader
   * reports them as positional.
   */
  get sourceMintedParaIds(): ReadonlySet<string> {
    return new Set(this.sourceRestores.flatMap(({ minted }) => minted));
  }
  /** Notes the opened package held without a reference: content, kept on save. */
  private readonly heldUnreferencedNotes: ReadonlySet<string>;
  /** Headers and footers a section of the opened package referenced. */
  private readonly referencedHeaderFootersAtOpen: ReadonlySet<string>;
  /** {@link retiredHeaderFooters} of the document it was read from. */
  private retiredHeaderFootersCache:
    { document: Document; retired: ReadonlySet<string> } | undefined;
  /** What earlier projections converted, reused by every later one. */
  private readonly caches: StoryProjectionCaches;
  /** How this session's changes meet content-control locks. */
  readonly lockAdmission: CanonicalSessionAdmission;

  constructor({
    document,
    projection,
    styles,
    sourceBlocks,
    sourceRestores = [],
    saveSource,
    caches,
    idLease,
    newOpId = () => crypto.randomUUID(),
    mutationOps = null,
    lockAdmission = CANONICAL_ADMISSION.edit,
  }: CanonicalSessionSeedOptions) {
    this.#protected = isProtectedDocument(document);
    this.lockAdmission = lockAdmission;
    this.newOpId = newOpId;
    this.mutationOps = mutationOps;
    this.leased =
      idLease === undefined
        ? undefined
        : new CanonicalIdLease(idLease, document);
    this.sourceBlocks = saveSource?.sourceBlocks ?? sourceBlocks;
    this.sourceRestores = saveSource?.sourceRestores ?? sourceRestores;
    this.caches = caches;
    this.heldUnreferencedNotes =
      saveSource?.heldUnreferencedNotes ?? notesHeldWithoutReference(document);
    this.referencedHeaderFootersAtOpen =
      saveSource?.referencedHeaderFootersAtOpen ??
      referencedHeaderFooters(document);
    this.openedDocument = saveSource?.openedDocument ?? document;
    this.boundControls = new BoundControlJournal(saveSource?.boundControls);
    this.saveTouched = new Set(saveSource?.saveTouched);
    this.touchedSinceOpen = new Set(saveSource?.touchedSinceOpen);
    this.saveStructure = saveSource?.saveStructure ?? "stable";
    this.saveBaseline = saveSource?.saveBaseline ?? null;
    this.currentDocument = document;
    this.currentProjection = projection;
    const blockIds = packageParagraphIds(document.package);
    // Seed the persistent paragraph-id index once from the opened package so
    // subsequent structural edits derive O(1) deltas rather than rescanning.
    packageParagraphIdIndex(document.package);
    this.sourceBlockIds = saveSource?.sourceBlockIds ?? new Set(blockIds);
    for (const blockId of blockIds)
      this.allocatedBlockIds.add(blockId.toUpperCase());
    this.advanceBlockId();
    this.styles = styles == null ? styles : structuredClone(styles);
    this.rememberSources(document.package.document.content);
  }

  /** Copy the live package and its save basis, with independent edit history. */
  fork(): Result<CanonicalSession, CanonicalSessionError> {
    if (this.isProtected) return refuse(PROTECTED_READ_ONLY, INVALID_REQUEST);
    const document = cloneDocumentWithParagraphPropertySources(this.document);
    return seedCanonicalSession(
      document,
      document.package.styles,
      { mutationOps: this.mutationOps, lockAdmission: this.lockAdmission },
      this,
    );
  }

  /** The document without a word still being composed, which `document` refuses to leave out. */
  get committedDocument(): ReadonlyDocument {
    return this.currentDocument;
  }

  /** Render only the committed comment projection while provisional IME blocks document snapshots. */
  getCommittedComments(): Comment[] {
    return structuredClone(survivingComments(this.currentDocument));
  }

  /** Whether the session's edits apply directly or as suggestions. */
  get editingMode(): CanonicalSessionMode["type"] {
    return this.mode.type;
  }

  setMode(mode: CanonicalSessionMode): void {
    if (this.isProtected) return;
    if (
      this.mode.type !== mode.type ||
      (this.mode.type === "suggesting" &&
        mode.type === "suggesting" &&
        this.mode.author !== mode.author)
    )
      this.breakUndoGroup();
    this.mode =
      mode.type === "editing"
        ? { type: "editing" }
        : { type: "suggesting", author: mode.author };
  }

  hasStyle(styleId: string): boolean {
    return (
      (this.styles ?? this.currentDocument.package.styles)?.styles.some(
        (style) => style.styleId === styleId,
      ) ?? false
    );
  }

  private advanceBlockId(): void {
    while (
      this.allocatedBlockIds.has(
        this.nextBlockId.toString(16).padStart(8, "0").toUpperCase(),
      )
    )
      this.nextBlockId += 1;
  }

  private freshBlockId(): Result<string, CanonicalSessionError> {
    if (this.leased !== undefined) {
      const fresh = this.freshBlockIds([1]);
      if (fresh.isErr()) return fresh;
      const id = fresh.value[0]?.[0];
      return id === undefined
        ? refuse("The paragraph identity lease is exhausted.", ID_SPACE)
        : Result.ok(id);
    }
    if (this.nextBlockId > 0x7fffffff)
      return refuse("The paragraph identity space is exhausted.", ID_SPACE);
    return Result.ok(
      this.nextBlockId.toString(16).padStart(8, "0").toUpperCase(),
    );
  }

  /**
   * Paragraph identities for one prepared batch, one group per requested count;
   * none matches a live or retired identity and no two groups overlap. Nothing is
   * reserved until the batch applies, so a batch asks once for all its groups.
   */
  freshBlockIds(
    counts: readonly number[],
  ): Result<string[][], CanonicalSessionError> {
    const total = counts.reduce((sum, count) => sum + count, 0);
    const ids: string[] = [];
    if (this.leased !== undefined) {
      const leased = freshLeasedIds({
        lease: this.leased.lease,
        kind: ID_LEASE_KINDS.PARAGRAPH,
        count: total,
        taken: (id) => this.allocatedBlockIds.has(formatParaId(id)),
      });
      if (leased.length < total)
        return refuse("The paragraph identity lease is exhausted.", ID_SPACE);
      ids.push(...leased.map(formatParaId));
    }
    for (let candidate = this.nextBlockId; ids.length < total; candidate += 1) {
      if (candidate > 0x7fffffff)
        return refuse("The paragraph identity space is exhausted.", ID_SPACE);
      const id = candidate.toString(16).padStart(8, "0").toUpperCase();
      if (!this.allocatedBlockIds.has(id)) ids.push(id);
    }
    const groups: string[][] = [];
    let offset = 0;
    for (const count of counts) {
      groups.push(ids.slice(offset, offset + count));
      offset += count;
    }
    return Result.ok(groups);
  }

  /**
   * One tracked-change record for each main-story paragraph `blockIds` names,
   * in order, for a change a suggestion records on it; `undefined` while edits
   * apply directly. The ids are free in the current document and nothing
   * reserves them until the batch applies, so a batch asks once.
   */
  suggestionRevisions(
    blockIds: readonly string[],
  ): Result<PropertyChangeInfo[] | undefined, CanonicalSessionError> {
    if (this.mode.type === "editing") return Result.ok(undefined);
    const { author } = this.mode;
    // The allocation counts several records for every paragraph in its range.
    const allocated = this.allocateIntentIds(
      this.currentDocument,
      { type: "deleteParagraphs", story: OP_STORIES.MAIN, blockIds },
      this.leased?.lease,
    );
    if (allocated.isErr()) return refuseOp(allocated.error);
    const { revisionId, newIds } = allocated.value;
    const date = new Date().toISOString();
    const infos = [revisionId, ...newIds.revision]
      .slice(0, blockIds.length)
      .map((id) => ({ id, author, date }));
    return infos.length === blockIds.length
      ? Result.ok(infos)
      : refuse("The revision identity space is exhausted.", ID_SPACE);
  }

  private intentMode(
    document: Document,
    intent: EditorIntent,
    mode: CanonicalSessionMode = this.mode,
  ): Result<EditorIntentMode, DocumentOpRefusal> {
    const leased =
      this.leased === undefined ? {} : { idLease: this.leased.lease };
    if (
      mode.type === "editing" &&
      !this.intentNeedsIdentityIds(document, intent)
    )
      return Result.ok({
        type: "editing",
        reservedBlockIds: this.allocatedBlockIds,
        ...leased,
      });
    const allocated = this.allocateIntentIds(
      document,
      intent,
      this.leased?.lease,
    );
    if (allocated.isErr()) return allocated;
    const ids = allocated.value;
    return Result.ok(
      mode.type === "editing"
        ? {
            type: "editing",
            newIds: ids.newIds,
            reservedBlockIds: this.allocatedBlockIds,
            ...leased,
          }
        : {
            type: "suggesting",
            reservedBlockIds: this.allocatedBlockIds,
            ...leased,
            revision: {
              id: ids.revisionId,
              author: mode.author,
              date: new Date().toISOString(),
            },
            newIds: ids.newIds,
          },
    );
  }

  private intentNeedsIdentityIds(
    document: Document,
    intent: EditorIntent,
  ): boolean {
    let blockIds: readonly string[];
    switch (intent.type) {
      case "table":
      case "tableRow":
      case "tableBlock":
      case "insertParagraphs":
      case "deleteParagraphs":
        return true;
      case "generateTOC":
      case "setList":
      case "formatParagraph":
        return false;
      case "setHyperlink":
      case "removeHyperlink":
      case "insertHyperlink":
      case "replaceFragment":
      case "pasteBlocks":
      case "moveFragment":
      case "moveBlocks":
        return true;
      case "replaceText":
      case "insertAtom":
      case "formatRun":
        if (intent.from.blockId !== intent.to.blockId) return true;
        blockIds = [intent.from.blockId];
        break;
      case "splitParagraph":
        if (intent.to !== undefined && intent.at.blockId !== intent.to.blockId)
          return true;
        blockIds = [intent.at.blockId];
        break;
      case "joinParagraphs":
        blockIds = [intent.blockId, intent.nextBlockId];
        break;
      default: {
        const unreachable: never = intent;
        return unreachable;
      }
    }
    const hasIdentity = (value: unknown): boolean => {
      if (typeof value !== "object" || value === null) return false;
      if (Array.isArray(value)) return value.some(hasIdentity);
      if (
        "id" in value &&
        typeof value.id === "number" &&
        ("author" in value || "sdtType" in value)
      )
        return true;
      return Object.values(value).some(hasIdentity);
    };
    const story = intentStory(intent);
    return blockIds.some((blockId) => {
      const paragraph =
        document === this.currentDocument && story === OP_STORIES.MAIN
          ? this.currentProjection.paragraph(blockId)?.source
          : findStoryBody(document, story)?.content.find(
              (block) => block.type === "paragraph" && block.paraId === blockId,
            );
      return paragraph !== undefined && hasIdentity(paragraph);
    });
  }

  /** Record each paragraph among `blocks` as the owner of its id. */
  private rememberSources(blocks: readonly BlockContent[]): void {
    for (const block of blocks) {
      if (block.type === "paragraph" && block.paraId !== undefined)
        this.sourceOwners.set(block.paraId, block);
    }
  }

  get document(): ReadonlyDocument {
    if (this.isComposing)
      throw new CanonicalSessionError({
        ground: COMPOSING,
        reason: "refused",
        message: "Composition must finish before taking a snapshot.",
      });
    return this.currentDocument;
  }

  /**
   * The `header:<rId>` and `footer:<rId>` parts a resolution retired: the
   * opened package referenced them and no section names them now. A save
   * drops them; a reader lists them no more.
   */
  retiredHeaderFooters(): ReadonlySet<string> {
    const document = this.currentDocument;
    if (this.retiredHeaderFootersCache?.document !== document)
      this.retiredHeaderFootersCache = {
        document,
        retired: retiredHeaderFooters(
          document,
          this.referencedHeaderFootersAtOpen,
        ),
      };
    return this.retiredHeaderFootersCache.retired;
  }

  captureSaveSnapshot(): CanonicalSaveSnapshot {
    if (this.isProtected)
      throw new CanonicalSessionError({
        ground: INVALID_REQUEST,
        reason: "refused",
        message: PROTECTED_READ_ONLY,
      });
    if (this.isComposing)
      throw new CanonicalSessionError({
        ground: { condition: CANONICAL_CONDITION.composing },
        reason: "refused",
        message:
          "Composition must finish before saving the canonical document.",
      });
    const blocks = this.saveBaseline?.sourceBlocks ?? this.sourceBlocks;
    // Compare the story before restoring any individual block changes its spelling.
    const stories = withUneditedSourceRestored(
      this.currentDocument,
      blocks.size === this.sourceBlocks.size
        ? this.sourceRestores
        : this.sourceRestores.filter(({ story }) => story !== OP_STORIES.MAIN),
    );
    const restored =
      stories.package.document.content ===
      this.currentDocument.package.document.content
        ? restoreSourceBlocks({
            document: stories,
            restores: blocks,
            sourceBlockOf: (id) => this.currentProjection.sourceBlockOf(id),
          })
        : stories;
    if (restored !== this.currentDocument) {
      copyDocumentParagraphPropertySourceContract(
        restored,
        this.currentDocument,
      );
      copyNormalizedSourceParts(restored, this.currentDocument);
    }
    const blockIds = packageParagraphIds(restored.package);
    const retainedBlockIdKeys = new Set(
      [
        ...this.sourceBlockIds,
        ...(this.saveBaseline?.blockIds ?? []),
        ...blockIds,
      ].map((blockId) => blockId.toUpperCase()),
    );
    const document = cloneDocumentWithParagraphPropertySources(restored);
    const noteParagraphs = this.noteParagraphChanges();
    const boundControls = this.boundControls.capture();
    this.capturedIds = { version: this.currentVersion, blockIds };
    return {
      document,
      ...(this.saveBaseline === null
        ? {}
        : {
            saveBaseline: {
              buffer: this.saveBaseline.buffer,
              document: this.saveBaseline.document,
            },
          }),
      version: this.currentVersion,
      changedBlockIds: [...this.saveTouched].filter((blockId) =>
        retainedBlockIdKeys.has(blockId.toUpperCase()),
      ),
      structure: this.saveStructure,
      heldUnreferencedNotes: this.heldUnreferencedNotes,
      referencedHeaderFootersAtOpen: this.referencedHeaderFootersAtOpen,
      headerFootersAsRead:
        this.saveBaseline?.headerFooters ??
        headerFootersOf(this.openedDocument),
      noteParagraphs,
      ...(boundControls === undefined ? {} : { boundControls }),
      restoredSinceSource: this.paragraphsRestoredSinceSource(
        new Set(
          noteParagraphs.changedSinceSource.map((id) => id.toUpperCase()),
        ),
      ),
    };
  }

  /**
   * The paragraphs an edit touched since the session opened whose content is
   * again what the opened document held, between the same neighbours: an
   * edit and its undo, or a change and its rejection, left them as they were.
   * A paragraph added or removed beside one is placed by it, so it stays a
   * change, and so does a note paragraph in `changedNotes`, whose note
   * changed around it.
   */
  private paragraphsRestoredSinceSource(
    changedNotes: ReadonlySet<string>,
  ): readonly string[] {
    if (this.touchedSinceOpen.size === 0) return [];
    const current = storyParagraphsOf(this.currentDocument);
    const opened = storyParagraphsOf(this.openedDocument);
    const neighbours = (paragraphs: Map<string, Paragraph>) => {
      const ids = [...paragraphs.keys()];
      return new Map(
        ids.map((id, index) => [
          id,
          `${ids[index - 1] ?? ""}|${ids[index + 1] ?? ""}`,
        ]),
      );
    };
    const currentNeighbours = neighbours(current);
    const openedNeighbours = neighbours(opened);
    return [...this.touchedSinceOpen].filter((id) => {
      const key = id.toUpperCase();
      const now = current.get(key);
      const then = opened.get(key);
      return (
        now !== undefined &&
        then !== undefined &&
        !changedNotes.has(key) &&
        currentNeighbours.get(key) === openedNeighbours.get(key) &&
        (now === then || canonicalJson(now) === canonicalJson(then))
      );
    });
  }

  /**
   * The note paragraphs touched since the save baseline, and those that
   * differ from the opened document among the ones touched since it opened:
   * a note an edit and its undo left as it was is no change. A paragraph the
   * edit left as it was still counts when its note changed around it (cells
   * merged, a row's or cell's revision), which no paragraph records.
   */
  private noteParagraphChanges(): CanonicalSaveSnapshot["noteParagraphs"] {
    if (this.touchedSinceOpen.size === 0)
      return { touched: [], changedSinceSource: [] };
    const current = noteParagraphsOf(this.currentDocument);
    const opened = noteParagraphsOf(this.openedDocument);
    const isNote = (id: string) =>
      current.has(id.toUpperCase()) || opened.has(id.toUpperCase());
    const noteJson = new Map<readonly BlockContent[], string>();
    const jsonOf = (note: readonly BlockContent[]): string => {
      const known = noteJson.get(note);
      if (known !== undefined) return known;
      const json = canonicalJson(note);
      noteJson.set(note, json);
      return json;
    };
    return {
      touched: [...this.saveTouched].filter(isNote),
      changedSinceSource: [...this.touchedSinceOpen].filter((id) => {
        const now = current.get(id.toUpperCase());
        const then = opened.get(id.toUpperCase());
        if (now === undefined || then === undefined) return now !== then;
        if (
          now.paragraph !== then.paragraph &&
          canonicalJson(now.paragraph) !== canonicalJson(then.paragraph)
        )
          return true;
        return now.note !== then.note && jsonOf(now.note) !== jsonOf(then.note);
      }),
    };
  }

  /**
   * Start making the package saved at `version` the baseline later saves
   * patch against. Edits from now on are counted from that version too, so
   * {@link completeSaveBaseline} can swap the counts without losing one.
   * Refused unless `version` is the current one.
   */
  beginSaveBaseline(version: number): boolean {
    if (this.isProtected || this.isComposing || version !== this.currentVersion)
      return false;
    this.pendingSaveBaseline = {
      version,
      blockIds:
        this.capturedIds?.version === version
          ? this.capturedIds.blockIds
          : undefined,
      headerFooters: headerFootersOf(this.currentDocument),
      touched: new Set(),
      structure: "stable",
    };
    return true;
  }

  /**
   * Make `saved`, the package written at `version` as parsed, the baseline:
   * later saves patch it and count changes from that version, and an undo
   * past it counts as a change like any other edit. Declined, keeping the
   * previous baseline and its counts, when a later save started, or when
   * no snapshot was captured for that version, or when `saved` does not hold
   * the snapshot's paragraphs in the same order or the same headers and footers.
   */
  completeSaveBaseline(version: number, saved: Document): boolean {
    const pending = this.pendingSaveBaseline;
    if (pending?.version !== version) return false;
    this.pendingSaveBaseline = null;
    const expected = pending.blockIds;
    if (expected === undefined) return false;
    const blockIds = packageParagraphIds(saved.package);
    const buffer = saved.originalBuffer;
    if (
      buffer === undefined ||
      getDocumentSourceBaseline(saved).type !== "captured" ||
      blockIds.length !== expected.length ||
      blockIds.some(
        (blockId, index) =>
          blockId.toUpperCase() !== expected[index]?.toUpperCase(),
      ) ||
      !sameStoryParts(saved, this.currentDocument)
    )
      return false;
    this.saveBaseline = {
      sourceBlocks: eligibleRestores({
        restores: this.sourceBlocks,
        opened: this.openedDocument,
        saved,
      }),
      version,
      blockIds,
      buffer,
      document: saveBaselineOf(saved, buffer),
      headerFooters: pending.headerFooters,
    };
    this.saveTouched = pending.touched;
    this.saveStructure = pending.structure;
    return true;
  }

  get projection(): CanonicalProjection {
    return this.currentProjection;
  }

  /** The caret the last published edit returned, when the editor shows it at `position`. */
  private editCaretAt(
    projection: CanonicalProjection,
    position: number,
  ): TextPosition | undefined {
    const caret = this.currentSelection;
    if (
      caret === null ||
      caret.type !== "text" ||
      caret.anchor.offset !== caret.head.offset ||
      caret.anchor.blockId !== caret.head.blockId ||
      (caret.anchor.zeroWidthBefore ?? null) !==
        (caret.head.zeroWidthBefore ?? null) ||
      !sameStory(caret.head.story, projection.story)
    )
      return undefined;
    const shown = projection.positionAt(caret.head);
    return shown.isOk() && shown.value === position ? caret.head : undefined;
  }
  get selection(): CanonicalSelection | null {
    return this.currentSelection;
  }
  /**
   * Record the selection the editor of a header, footer or note shows, so a
   * peer's edit to the story moves it with the text (`storySelection`). The
   * state must show the story's current projection.
   */
  recordStorySelection(
    state: EditorState,
    story: CanonicalSecondaryStory,
  ): Result<void, CanonicalSessionError> {
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const projection = projected.value;
    if (state.doc !== projection.doc && !state.doc.eq(projection.doc))
      return refuse(
        "The story editor shows a stale canonical projection.",
        STALE,
      );
    const selection = projection.selectionAt(state);
    // A selection the session cannot hold (a node selection on a note's
    // mark) replaces the one held before, so nothing restores that one.
    if (selection.isErr()) {
      this.storySelections.delete(storyProjectionKey(story));
      return selection;
    }
    this.storySelections.set(storyProjectionKey(story), selection.value);
    return Result.ok(undefined);
  }
  /**
   * The selection the editor of `story` last recorded or committed, moved
   * over every peer's edit since; null before its editor recorded one.
   */
  storySelection(story: CanonicalSecondaryStory): CanonicalSelection | null {
    return this.storySelections.get(storyProjectionKey(story)) ?? null;
  }
  /** Every paragraph identity this session has read or minted, live or retired. */
  get reservedBlockIds(): ReadonlySet<string> {
    return this.allocatedBlockIds;
  }
  /** The ids this session may still mint, when it holds a lease. */
  get idLease(): IdLease | undefined {
    return this.leased?.lease;
  }
  /**
   * Take the lease a room granted a session opened before it joined: from
   * then on every id it mints comes from the lease. Only an unedited session
   * without a lease takes one.
   */
  adoptIdLease(lease: IdLease): Result<void, CanonicalSessionError> {
    if (this.isProtected) return refuse(PROTECTED_READ_ONLY, INVALID_REQUEST);
    if (this.leased !== undefined)
      return refuse("The session already holds an id lease.", INVALID_REQUEST);
    if (this.currentVersion !== 0)
      return refuse(
        "The session was edited before it took an id lease.",
        INVALID_REQUEST,
      );
    this.leased = new CanonicalIdLease(lease, this.currentDocument);
    return Result.ok(undefined);
  }
  /** Add blocks the authority granted; ids this session already minted stay spent. */
  extendIdLease(lease: IdLease): Result<void, CanonicalSessionError> {
    if (this.leased === undefined)
      return refuse(
        "The session was created without an id lease.",
        INVALID_REQUEST,
      );
    this.leased.extend(lease);
    return Result.ok(undefined);
  }
  get version(): number {
    return this.currentVersion;
  }
  get canUndo(): boolean {
    return this.applied.length > 0;
  }
  get canRedo(): boolean {
    return this.undone.length > 0;
  }

  get isComposing(): boolean {
    return this.lifecycle.type === "composing";
  }

  breakUndoGroup(): void {
    this.groupingBoundary += 1;
  }

  beginComposition(): Result<void, CanonicalSessionError> {
    if (this.isProtected) return refuse(PROTECTED_READ_ONLY, INVALID_REQUEST);
    if (this.isComposing)
      return refuse("A canonical composition is already pending.", COMPOSING);
    this.lifecycle = { type: "composing" };
    this.breakUndoGroup();
    return Result.ok(undefined);
  }

  endComposition(): void {
    this.lifecycle = { type: "committed" };
    this.breakUndoGroup();
  }

  private checkState(
    state: EditorState,
    projection = this.projection,
  ): Result<void, CanonicalSessionError> {
    if (this.isProtected) return refuse(PROTECTED_READ_ONLY, INVALID_REQUEST);
    if (this.isComposing)
      return refuse(
        "Composition must finish before committing another edit.",
        COMPOSING,
      );
    if (state.doc !== projection.doc && !state.doc.eq(projection.doc)) {
      return refuse("The input uses a stale canonical projection.", STALE);
    }
    return Result.ok(undefined);
  }

  prepareReplace(
    state: EditorState,
    {
      from,
      to,
      text,
      story = OP_STORIES.MAIN,
      semantic = "replacement",
      compositionPhase,
      time = Date.now(),
    }: CanonicalReplaceTextInput,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const projection = projected.value;
    const checked = this.checkState(state, projection);
    if (checked.isErr()) return checked;
    if (!Number.isFinite(time))
      return refuse("The input time is invalid.", INVALID_REQUEST);
    if (
      !Number.isSafeInteger(from) ||
      !Number.isSafeInteger(to) ||
      from < 0 ||
      to > projection.doc.content.size ||
      from > to ||
      hasIllegalXmlCharacters(text) ||
      /[\t\r\n]/u.test(text)
    ) {
      return refuse(
        "Canonical input accepts a well-formed text replacement.",
        INVALID_REQUEST,
      );
    }
    if (from === to && text.length === 0)
      return noChange("The input makes no text change.");
    const replacesStructuralSelection =
      state.selection instanceof AllSelection &&
      from === state.selection.from &&
      to === state.selection.to;
    if (state.selection instanceof CellSelection) {
      if (from !== state.selection.from || to !== state.selection.to)
        return refuse(
          "A replacement range cannot partially address a cell selection.",
          INVALID_REQUEST,
        );
      // Typing over selected cells clears each of them and writes the text
      // into the first, as the editor does.
      const ranges = canonicalCellSelectionRanges(state.selection);
      if (ranges.length === 0)
        return refuse(
          "The selected cells contain no editable text.",
          INVALID_REQUEST,
        );
      const intents: EditorIntent[] = [];
      let first = true;
      for (const range of ranges) {
        const edges = projection.rangeEdgesAt(range.from, range.to);
        const cellFrom = projection.inputAddressAt(range.from, edges.start);
        if (cellFrom.isErr()) return cellFrom;
        const cellTo = projection.inputAddressAt(range.to, edges.end);
        if (cellTo.isErr()) return cellTo;
        intents.push({
          type: "replaceText",
          from: cellFrom.value,
          to: cellTo.value,
          text: first ? text : "",
        });
        first = false;
      }
      return this.prepareIntents(state, { intents, semantic });
    }
    // A group drawing's picture and text box anchors go together.
    const { from: inputFrom, to: inputTo } = rangeAcrossGroupDrawings(
      state.doc,
      replacesStructuralSelection
        ? canonicalSelectionRange(state)
        : { from, to },
    );
    const edges =
      inputFrom === inputTo
        ? { start: "caret" as const, end: "caret" as const }
        : projection.rangeEdgesAt(inputFrom, inputTo);
    // Typing goes on where the last edit left the caret: an editor position
    // can stand for several source gaps between markers, and the edit's own
    // caret names the one right after the text it wrote.
    const editCaret = this.editCaretAt(projection, inputFrom);
    const start =
      inputFrom === inputTo && editCaret !== undefined
        ? Result.ok(editCaret)
        : projection.inputAddressAt(inputFrom, edges.start);
    if (start.isErr()) return start;
    const end =
      inputFrom === inputTo
        ? start
        : projection.inputAddressAt(inputTo, edges.end);
    if (end.isErr()) return end;
    const preSelection = projection.selectionAt(state);
    if (preSelection.isErr()) return preSelection;
    const inside = controlEdgesAt(state.doc, inputFrom, inputTo);
    const intent = {
      type: "replaceText",
      from: start.value,
      to: end.value,
      text,
      ...(Object.keys(inside).length === 0 ? {} : { inside }),
      ...(state.storedMarks === null
        ? {}
        : {
            runPropsPatch: runFormattingPatchFromMarks(
              state.selection.$from.marks(),
              state.storedMarks,
            ),
          }),
    } as const satisfies EditorIntent;
    const mode = this.intentMode(this.currentDocument, intent);
    if (mode.isErr()) return refuseOp(mode.error);
    const compiled = this.requireMutationOps().compileEditorIntent(
      this.currentDocument,
      {
        intent: outsideFieldInstruction(this.currentDocument, intent),
        mode: mode.value,
      },
    );
    if (compiled.isErr()) {
      return compiled.error.reason === DOCUMENT_OP_REFUSAL_REASONS.NO_CHANGE
        ? noChange(compiled.error.message)
        : refuseOp(compiled.error);
    }
    const { ops, selection: caret } = compiled.value;
    const postSelection = {
      type: "text",
      anchor: caret,
      head: caret,
    } as const satisfies CanonicalSelection;
    const preDocument = this.currentDocument;
    const isCaret = state.selection.empty;
    const deletion =
      isCaret &&
      text.length === 0 &&
      (semantic === "deleteBackward" || semantic === "deleteForward")
        ? deletionRange(
            state,
            semantic === "deleteBackward" ? "backward" : "forward",
          )
        : null;
    const run =
      isCaret &&
      ((semantic === "typing" &&
        from === to &&
        from === state.selection.head) ||
        (deletion?.isOk() &&
          deletion.value.from === from &&
          deletion.value.to === to));
    const grouping = run ? "run" : "isolated";
    const groupingKey = {
      preSelection: preSelection.value,
      postSelection,
      semantic,
      grouping:
        compositionPhase === "correction" ? "compositionCorrection" : grouping,
      time,
      boundary: this.groupingBoundary,
    } as const satisfies JournalGroupingKey;
    // Decided now: publishing refuses once the version or the grouping
    // boundary moved, so the open step is still the one read here.
    const group = this.applied.at(-1);
    const previous = group?.entries.at(-1);
    const joins =
      group !== undefined &&
      previous !== undefined &&
      continuesGroup(previous, groupingKey);
    return this.stage({
      state,
      story,
      batches: [ops],
      selection: postSelection,
      origin: "input",
      history: joins ? "joined" : "opened",
      typed: TYPED_SEMANTICS.has(semantic),
      ...(semantic === "typing" && inputFrom === inputTo && text.length > 0
        ? { typing: { at: start.value, after: caret, text } }
        : {}),
      // The compiler's own application of exactly these ops, when it made one.
      ...(compiled.value.applied === undefined
        ? {}
        : { stagedApplied: compiled.value.applied }),
      onPublish: (inverse, version, shown) => {
        const entry = {
          type: "applied",
          inverse,
          ...groupingKey,
          preDocument,
          postDocument: this.currentDocument,
          version,
          origin: "input",
        } as const satisfies AppliedJournalEntry;
        if (group !== undefined && joins) {
          group.entries.push(entry);
          group.postSelection = shown;
        } else {
          this.applied.push({
            entries: [entry],
            undo: { type: "entries" },
            preSelection: preSelection.value,
            postSelection: shown,
          });
        }
        this.undone.length = 0;
      },
    });
  }

  /**
   * A structural edit over selected cells: each selected cell is cleared and
   * the edit happens at the start of the first, as the editor's own command
   * does over a cell selection. One commit, so one undo step.
   */
  prepareCellSelectionStructure(
    state: EditorState,
    structure: (at: TextPosition) => EditorIntent,
    {
      resourceOps = [],
      semantic = "structure",
      story = OP_STORIES.MAIN,
    }: {
      resourceOps?: readonly DocumentOp[];
      semantic?: CanonicalInputSemantic;
      /** The story whose editor holds the cell selection. */
      story?: OpStory;
    } = {},
  ): Result<CanonicalCommit, CanonicalSessionError> {
    if (!(state.selection instanceof CellSelection))
      return refuse(
        "The structural edit needs a cell selection.",
        INVALID_REQUEST,
      );
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const projection = projected.value;
    const intents: EditorIntent[] = [];
    let first: TextPosition | undefined;
    for (const range of canonicalCellSelectionRanges(state.selection)) {
      const edges = projection.rangeEdgesAt(range.from, range.to);
      const cellFrom = projection.inputAddressAt(range.from, edges.start);
      if (cellFrom.isErr()) return cellFrom;
      const cellTo = projection.inputAddressAt(range.to, edges.end);
      if (cellTo.isErr()) return cellTo;
      first ??= cellFrom.value;
      if (
        cellFrom.value.blockId !== cellTo.value.blockId ||
        cellFrom.value.offset !== cellTo.value.offset
      )
        intents.push({
          type: "replaceText",
          from: cellFrom.value,
          to: cellTo.value,
          text: "",
        });
    }
    if (first === undefined)
      return refuse("The cell selection is empty.", INVALID_REQUEST);
    intents.push(structure({ ...first, offset: 0, zeroWidthBefore: 0 }));
    return this.prepareIntents(state, { intents, resourceOps, semantic });
  }

  prepareIntent(
    state: EditorState,
    intent: EditorIntent,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    return this.prepareIntents(state, { intents: [intent] });
  }

  prepareIntents(
    state: EditorState,
    {
      intents,
      resourceOps = [],
      semantic = "structure",
      contentStory,
    }: {
      intents: readonly EditorIntent[];
      resourceOps?: readonly DocumentOp[];
      semantic?: CanonicalInputSemantic;
      /**
       * The story whose part the relationship ids of the content the intents
       * place were read in; the story each places it into when absent. A
       * move's content was read in the story it moves out of.
       */
      contentStory?: RelationshipStory;
    },
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const first = intents.at(0);
    if (first === undefined) return noChange("The intent batch is empty.");
    // Re-anchor the live package in the persistent paragraph-id index before
    // compiling/applying ops so a minor GC between keys cannot force a rescan.
    packageParagraphIdIndex(this.currentDocument.package);
    const story = intentStory(first);
    if (intents.some((intent) => !sameStory(story, intentStory(intent))))
      return refuse(
        "A compound input must address one story.",
        INVALID_REQUEST,
      );
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const checked = this.checkState(state, projected.value);
    if (checked.isErr()) return checked;
    const preSelection = projected.value.selectionAt(state);
    if (preSelection.isErr()) return preSelection;
    let document = this.currentDocument;
    let postSelection = preSelection.value;
    // Each application below settles at its own end: the commit carries
    // each as its own batch.
    const batches: (readonly DocumentOp[])[] = [resourceOps];
    const edits: (OperationEffect & RecordedRevisionIds)[] = [];
    const append = ({
      document: next,
      inverse,
      touched,
      revisions,
      folded,
    }: AppliedDocumentOp) => {
      document = next;
      edits.push({ inverse, touched, revisions, folded });
    };
    if (resourceOps.length > 0) {
      const imported = this.requireMutationOps().applyDocumentOps(
        document,
        resourceOps,
      );
      if (imported.isErr()) return refuseOp(imported.error);
      append(imported.value);
    }
    // Content placed into another part than the one it was read in names,
    // there, the relationships it named where it was read.
    const rehomer = createRelationshipRehomer(document);
    const placed = intents.map((intent) =>
      rehomedIntent(rehomer, intent, contentStory),
    );
    const rehoming = rehomer.resourcesOp();
    if (rehoming !== undefined) {
      const rehomed = this.requireMutationOps().applyDocumentOps(document, [
        rehoming,
      ]);
      if (rehomed.isErr()) return refuseOp(rehomed.error);
      append(rehomed.value);
      batches.push([rehoming]);
    }
    let intentIndex = 0;
    while (intentIndex < placed.length) {
      const intent = placed[intentIndex];
      if (intent === undefined) break;
      // Coalesce a contiguous run of independent `formatParagraph` intents
      // (no `newList`, no multiplayer id lease) into one batch so mark-owner
      // lookup, revision-id allocation, and `applyDocumentOps` run once.
      if (
        intent.type === "formatParagraph" &&
        intent.newList === undefined &&
        this.leased === undefined
      ) {
        let runEnd = intentIndex + 1;
        while (runEnd < placed.length) {
          const next = placed[runEnd];
          if (
            next === undefined ||
            next.type !== "formatParagraph" ||
            next.newList !== undefined
          ) {
            break;
          }
          runEnd += 1;
        }
        if (runEnd - intentIndex >= 2) {
          const run: Extract<EditorIntent, { type: "formatParagraph" }>[] = [];
          for (let k = intentIndex; k < runEnd; k += 1) {
            const item = placed[k];
            if (item?.type === "formatParagraph") run.push(item);
          }
          const batchMode =
            this.mode.type === "editing"
              ? ({ type: "editing" } as const)
              : ({
                  type: "suggesting",
                  author: this.mode.author,
                  date: new Date().toISOString(),
                } as const);
          const compiledBatch =
            this.requireMutationOps().compileParagraphFormatIntents(document, {
              intents: run,
              mode: batchMode,
            });
          if (compiledBatch.isErr()) return intentRefusal(compiledBatch.error);
          if (compiledBatch.value !== null) {
            const applied = this.requireMutationOps().applyDocumentOps(
              document,
              compiledBatch.value,
            );
            if (applied.isErr()) return intentRefusal(applied.error);
            append(applied.value);
            batches.push(compiledBatch.value);
            intentIndex = runEnd;
            continue;
          }
        }
      }
      const mode = this.intentMode(document, intent);
      if (mode.isErr()) return intentRefusal(mode.error);
      const compiled = this.requireMutationOps().compileEditorIntent(document, {
        intent: outsideFieldInstruction(document, intent),
        mode: mode.value,
        firstBlockId: this.nextBlockId,
      });
      if (compiled.isErr()) return intentRefusal(compiled.error);
      // The compiler's own application of exactly these ops, when it made one.
      const applied =
        compiled.value.applied === undefined
          ? this.requireMutationOps().applyDocumentOps(
              document,
              compiled.value.ops,
            )
          : Result.ok(compiled.value.applied);
      if (applied.isErr()) return intentRefusal(applied.error);
      append(applied.value);
      batches.push(compiled.value.ops);
      if (
        this.mode.type === "suggesting" &&
        (intent.type === "setHyperlink" || intent.type === "removeHyperlink")
      ) {
        // The struck text keeps its place and each changed copy follows it,
        // so the selection runs from its start to the end of the last copy.
        postSelection = {
          type: "text",
          anchor: intent.from,
          head: compiled.value.selection,
        };
      } else if (
        this.mode.type === "suggesting" &&
        intent.type === "generateTOC"
      ) {
        postSelection = {
          type: "text",
          anchor: compiled.value.selection,
          head: compiled.value.selection,
        };
      } else if (intent.type === "generateTOC") {
        const mapping = {
          at: intent.at,
          after: compiled.value.selection,
          ops: compiled.value.ops,
        };
        postSelection = Object.assign({}, postSelection, {
          anchor: mapTocSelection(postSelection.anchor, mapping),
          head: mapTocSelection(postSelection.head, mapping),
        });
      } else if (
        intent.type !== "setHyperlink" &&
        intent.type !== "removeHyperlink" &&
        intent.type !== "formatRun" &&
        intent.type !== "formatParagraph" &&
        intent.type !== "setList"
      ) {
        postSelection = {
          type: "text",
          anchor: compiled.value.selection,
          head: compiled.value.selection,
        };
      }
      intentIndex += 1;
    }
    const stagedApplied = {
      ...this.requireMutationOps().combineEditEffects(document, edits),
      ...combineRecordedRevisions(edits),
    };
    return this.prepareJournalledOps({
      state,
      batches,
      postSelection,
      stagedApplied,
      semantic,
    });
  }

  prepareOps(
    state: EditorState,
    ops: readonly DocumentOp[],
    postSelection: CanonicalSelection,
    {
      contentStory,
    }: {
      /**
       * The story whose part the relationship ids of the content the
       * operations place were read in; the story each places it into when
       * absent.
       */
      contentStory?: RelationshipStory;
    } = {},
  ): Result<CanonicalCommit, CanonicalSessionError> {
    if (contentStory === undefined)
      return this.prepareJournalledOps({
        state,
        batches: [ops],
        postSelection,
      });
    const rehomer = createRelationshipRehomer(this.currentDocument);
    const placed = ops.map((op) => rehomedOp(rehomer, op, contentStory));
    const rehoming = rehomer.resourcesOp();
    return this.prepareJournalledOps({
      state,
      batches: [rehoming === undefined ? placed : [rehoming, ...placed]],
      postSelection,
    });
  }

  /** Verify compiled insertions and stage only the chain this session applied. */
  beginVerifiedOperationStaging(access: symbol, admission: CanonicalAdmission) {
    if (access !== canonicalOperationStagingAccess)
      panic(
        "Only the public-operation compiler may stage verified operations.",
      );
    const base = this.currentDocument;
    const version = this.currentVersion;
    const verified = new WeakMap<
      VerifiedOperation,
      {
        before: Document;
        document: Document;
        op: StageableOperation;
        effect: OperationEffect;
        recorded: RecordedRevisionIds;
      }
    >();
    let document = base;
    // Each verified operation applied as its own batch.
    const batches: DocumentOp[][] = [];
    const effects: OperationEffect[] = [];
    const recorded: RecordedRevisionIds[] = [];

    return {
      apply: (
        before: Document,
        input: StageableOperation,
      ): Result<VerifiedOperation, DocumentOpRefusal> => {
        // Own the operation that is both applied and journalled. Neither
        // caller changes nor a speculative attempt can rewrite that pairing.
        const op = structuredClone(input);
        return this.requireMutationOps()
          .applyDocumentOps(before, [op])
          .map((applied) => {
            const {
              document: next,
              inverse,
              touched,
              revisions,
              folded,
            } = applied;
            const view = Object.freeze({
              document: next,
              revisions: Object.freeze([...revisions]),
              folded: Object.freeze([...folded]),
            });
            verified.set(view, {
              before,
              document: next,
              op,
              effect: { inverse, touched },
              recorded: { revisions, folded },
            });
            return view;
          });
      },
      append: (view: VerifiedOperation): boolean => {
        const step = verified.get(view);
        if (step === undefined || step.before !== document) return false;
        verified.delete(view);
        document = step.document;
        batches.push([step.op]);
        effects.push(step.effect);
        recorded.push(step.recorded);
        return true;
      },
      prepare: (
        state: EditorState,
        postSelection: CanonicalSelection,
      ): Result<CanonicalCommit, CanonicalSessionError> => {
        if (version !== this.currentVersion || base !== this.currentDocument)
          return refuse(
            "The compiled operations use a stale canonical document.",
            STALE,
          );
        const combined = this.requireMutationOps().combineEditEffects(
          document,
          effects,
        );
        return this.prepareJournalledOps({
          state,
          batches: [...batches],
          postSelection,
          stagedApplied: {
            ...combined,
            ...combineRecordedRevisions(recorded),
          },
          admission,
        });
      },
      /** Stage batches the compiler applied itself, in turn, under this admission. */
      prepareBatches: (
        state: EditorState,
        compiled: CanonicalBatches,
        postSelection: CanonicalSelection,
      ): Result<CanonicalCommit, CanonicalSessionError> =>
        this.prepareJournalledOps({
          state,
          batches: compiled,
          postSelection,
          admission,
        }),
    };
  }

  private prepareJournalledOps({
    state,
    batches,
    postSelection,
    stagedApplied,
    semantic = "structure",
    admission,
  }: JournalledOpsOptions): Result<CanonicalCommit, CanonicalSessionError> {
    const story = postSelection.anchor.story;
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const preSelection = projected.value.selectionAt(state);
    if (preSelection.isErr()) return preSelection;
    if (
      batches.every((ops) => ops.length === 0) ||
      stagedApplied?.inverse.length === 0
    )
      return noChange("The intent makes no document change.");
    const preDocument = this.currentDocument;
    return this.stage({
      state,
      story,
      batches: batches.filter((ops) => ops.length > 0),
      selection: postSelection,
      origin: "input",
      history: "opened",
      typed: TYPED_SEMANTICS.has(semantic),
      ...(stagedApplied === undefined ? {} : { stagedApplied }),
      ...(admission === undefined ? {} : { admission }),
      onPublish: (inverse, version, shown) => {
        const entry = {
          type: "applied",
          inverse,
          preSelection: preSelection.value,
          postSelection: shown,
          preDocument,
          postDocument: this.currentDocument,
          version,
          origin: "input",
          semantic,
          grouping: "isolated",
          time: Date.now(),
          boundary: this.groupingBoundary,
        } as const satisfies AppliedJournalEntry;
        this.applied.push({
          entries: [entry],
          undo: { type: "entries" },
          preSelection: preSelection.value,
          postSelection: shown,
        });
        this.undone.length = 0;
      },
    });
  }

  /**
   * Bring derived content (a host's derived fields) in line with the edit
   * just published: one commit that joins that edit's undo step, so undoing
   * the edit undoes both. Refused when no local edit is open.
   */
  prepareDerivedUpdate(
    state: EditorState,
    ops: readonly DocumentOp[],
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const group = this.applied.at(-1);
    if (group === undefined)
      return noChange("A derived update joins a local edit.");
    if (ops.length === 0)
      return noChange("The derived content is already current.");
    const selection = group.postSelection;
    const story = selection.anchor.story;
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const preDocument = this.currentDocument;
    return this.stage({
      state,
      story,
      batches: [ops],
      selection,
      origin: "input",
      history: "joined",
      onPublish: (inverse, version, shown) => {
        group.entries.push({
          type: "applied",
          inverse,
          preSelection: selection,
          postSelection: shown,
          preDocument,
          postDocument: this.currentDocument,
          version,
          origin: "input",
          semantic: "structure",
          grouping: "isolated",
          time: Date.now(),
          boundary: this.groupingBoundary,
        } as const satisfies AppliedJournalEntry);
        group.postSelection = shown;
        this.undone.length = 0;
      },
    });
  }

  /** Split the paragraph at the selection of the editor showing `story`. */
  prepareSplit(
    state: EditorState,
    story: OpStory = OP_STORIES.MAIN,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const projection = projected.value;
    const from = projection.inputAddressAt(state.selection.from);
    if (from.isErr()) return from;
    const to =
      state.selection.from === state.selection.to
        ? from
        : projection.inputAddressAt(state.selection.to);
    if (to.isErr()) return to;
    const source = projection.paragraph(from.value.blockId);
    const styles = Object.hasOwn(this.currentDocument.package, "styles")
      ? this.currentDocument.package.styles
      : this.styles;
    const nextStyle = styles?.styles.find(
      ({ styleId }) => styleId === source?.source.formatting?.styleId,
    )?.next;
    const fresh = this.freshBlockId();
    if (fresh.isErr()) return fresh;
    const intents: EditorIntent[] = [
      {
        type: "splitParagraph",
        at: from.value,
        to: to.value,
        newBlockId: fresh.value,
      },
    ];
    if (
      state.selection.empty &&
      source !== undefined &&
      from.value.offset === source.text.length &&
      nextStyle !== undefined &&
      nextStyle !== source.source.formatting?.styleId
    )
      intents.push({
        type: "formatParagraph",
        at: { ...from.value, offset: 0 },
        patch: { styleId: nextStyle },
      });
    return this.prepareIntents(state, { intents });
  }

  /** Join the paragraph at the caret of the editor showing `story` with its neighbour. */
  prepareJoin(
    state: EditorState,
    direction: "backward" | "forward",
    story: OpStory = OP_STORIES.MAIN,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const projection = projected.value;
    const checked = this.checkState(state, projection);
    if (checked.isErr()) return checked;
    if (!state.selection.empty)
      return refuse(
        "Join requires a collapsed text selection.",
        INVALID_REQUEST,
      );
    const at = projection.inputAddressAt(state.selection.from);
    if (at.isErr()) return at;
    const adjacent = adjacentEditorParagraphGroups(
      this.currentDocument,
      at.value.story,
      at.value.blockId,
      direction,
    );
    if (adjacent === undefined)
      return noChange("There is no adjacent paragraph to join.");
    const first = adjacent.first.paragraphs.at(-1);
    const second = adjacent.second.paragraphs.at(0);
    if (!first?.paraId || !second?.paraId)
      return noChange("There is no adjacent paragraph to join.");
    if (
      projection.paragraph(first.paraId)?.container !==
      projection.paragraph(second.paraId)?.container
    )
      return noChange("There is no adjacent paragraph to join.");
    // The same visible test that routed the key here. An input address moves past
    // tracked-deleted text, so it cannot say whether the caret is at the boundary.
    if (!isCanonicalJoinBoundary(state, direction))
      return refuse(
        "Join requires a caret at a paragraph boundary.",
        INVALID_REQUEST,
      );
    return this.prepareIntent(state, {
      type: "joinParagraphs",
      story: at.value.story,
      blockId: first.paraId,
      nextBlockId: second.paraId,
    });
  }

  prepareResolve(
    state: EditorState,
    {
      revisionIds,
      resolution,
      before = [],
    }: {
      revisionIds: readonly number[];
      resolution: "accept" | "reject";
      /** Operations applied ahead of the resolution, in the same commit. */
      before?: readonly DocumentOp[];
    },
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const checked = this.checkState(state);
    if (checked.isErr()) return checked;
    // A package sweep can contain only section or comment operations,
    // with no individual revision operation to check at dispatch.
    if (
      this.currentDocument.package.settings?.enforcedReview === "trackedChanges"
    ) {
      return refuse(
        "Document protection requires revisions to remain pending.",
        INVALID_REQUEST,
      );
    }
    const preSelection = this.projection.selectionAt(state);
    if (preSelection.isErr()) return preSelection;
    const resolve = (ids: readonly number[]) =>
      [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: ids,
          decision: resolution,
        },
      ] as const;
    // An id names its whole listed change: one split by a comment or a
    // hyperlink carries several ids, and resolving fewer leaves part pending.
    const changes = getTrackedChangeGroupsForIds(state.doc, revisionIds);
    // A change whose resolution breaks a lock stays pending; the rest resolve.
    const locks = this.requireMutationOps().canonicalRevisionLocks({
      document: this.currentDocument,
      story: OP_STORIES.MAIN,
      groups: changes,
      decision: resolution,
      admission: this.lockAdmission,
    });
    const firstHeld = locks.held.at(0);
    if (firstHeld !== undefined && locks.held.length === changes.length)
      return lockRefusal(firstHeld.violation);
    const lockHeld = locks.held.flatMap(({ ids }) => ids);
    const resolved = locks.unlocked.flat();
    const ops = [
      ...before,
      ...(resolved.length === 0 ? [] : resolve(resolved)),
    ];
    // Resolution can retire the selected paragraph; choose a valid result anchor before staging.
    const applied = this.requireMutationOps().applyDocumentOps(
      this.currentDocument,
      ops,
    );
    if (applied.isErr()) return refuseOp(applied.error);
    const projected = project({
      document: applied.value.document,
      styles: this.styles,
      caches: this.caches,
      previous: this.currentProjection,
    });
    if (projected.isErr()) return projected;
    const surviving = projected.value.paragraph(
      preSelection.value.head.blockId,
    );
    // The first paragraph may sit inside a table that opens the story.
    const first = projected.value.firstParagraph;
    if (first === undefined)
      return refuse("Resolution left no paragraph.", INTERNAL);
    let offset = surviving
      ? Math.min(preSelection.value.head.offset, surviving.text.length)
      : 0;
    if (surviving && splitsSurrogatePair(surviving.text, offset)) offset -= 1;
    const caret = {
      story: OP_STORIES.MAIN,
      blockId: surviving?.blockId ?? first.blockId,
      offset,
    };
    const prepared = this.prepareJournalledOps({
      state,
      batches: [ops],
      postSelection: { type: "text", anchor: caret, head: caret },
      stagedApplied: applied.value,
    });
    return prepared.isOk() && lockHeld.length > 0
      ? Result.ok({ ...prepared.value, lockHeld })
      : prepared;
  }

  /**
   * Accept or reject one pending suggestion. Rejecting it rejects its
   * revisions and removes the comments it proposes. Accepting it adopts its
   * revisions as ordinary tracked changes by `author`, keeping their ids, as
   * the editor does: the change then waits for review like any other. Its
   * comments stay as ordinary comments.
   *
   * With `story`, only the suggestion's part in that story resolves: its
   * revisions there and the comments it anchors there. Its records in other
   * stories stay pending, and resolve later the same way or whole.
   */
  prepareSuggestion(
    state: EditorState,
    {
      suggestionId,
      resolution,
      author,
      date,
      story: only,
    }: {
      suggestionId: string;
      resolution: "accept" | "reject";
      author: string;
      date: string;
      story?: OpStory;
    },
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const revisions = documentStories(this.currentDocument)
      .filter((story) => only === undefined || sameStory(story, only))
      .map((story) => ({
        story,
        infos: suggestionRevisionInfos(
          this.currentDocument,
          story,
          suggestionId,
        ),
      }))
      .filter(({ infos }) => infos.length > 0);
    const anchored =
      only === undefined
        ? undefined
        : commentIdsAnchoredIn(this.currentDocument, only);
    const commentIds = suggestedCommentIds(
      this.currentDocument,
      suggestionId,
    ).filter((id) => anchored === undefined || anchored.has(id));
    if (revisions.length === 0 && commentIds.length === 0)
      return noChange(`No pending suggestion ${suggestionId}.`);
    if (resolution === "reject")
      return this.prepareResolve(state, {
        revisionIds: [],
        resolution: "reject",
        // The comments go first, while the text they cover is still there.
        before: [
          ...commentIds.map((id) => ({
            type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
            id,
            scope: "thread" as const,
          })),
          // Resolve notes before body references can remove their stories.
          ...revisions
            .toSorted(
              ({ story: left }, { story: right }) =>
                Number(left === OP_STORIES.MAIN) -
                Number(right === OP_STORIES.MAIN),
            )
            .map(({ story }) => ({
              type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
              story,
              revisionIds: suggestionRevisionIds(
                this.currentDocument,
                story,
                suggestionId,
              ),
              decision: "reject" as const,
            })),
        ],
      });
    const checked = this.checkState(state);
    if (checked.isErr()) return checked;
    const selection = this.projection.selectionAt(state);
    if (selection.isErr()) return selection;
    const comments = this.currentDocument.package.document.comments ?? [];
    const ops: DocumentOp[] = [];
    for (const { story, infos } of revisions)
      ops.push({
        type: DOCUMENT_OP_TYPES.SET_REVISION_INFO,
        story,
        infos: infos.map(({ id }) => ({ id, author, date })),
      });
    for (const comment of comments)
      if (commentIds.includes(comment.id))
        ops.push({
          type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
          id: comment.id,
          content: comment.content,
          patch: { suggestionId: null },
        });
    return this.prepareJournalledOps({
      state,
      batches: [ops],
      postSelection: selection.value,
    });
  }

  projectStory(
    story: OpStory,
  ): Result<CanonicalProjection, CanonicalSessionError> {
    if (story === OP_STORIES.MAIN) return Result.ok(this.projection);
    const key = storyProjectionKey(story);
    const body = findStoryBody(this.currentDocument, story);
    if (body === undefined) {
      this.storyProjections.delete(key);
      return refuse("The canonical story no longer exists.", STALE);
    }
    const cached = this.storyProjections.get(key);
    const { styles, theme } = this.currentDocument.package;
    if (
      cached?.content === body.content &&
      cached.styles === styles &&
      cached.theme === theme
    )
      return Result.ok(cached.projection);
    const projected = project({
      document: this.currentDocument,
      styles: this.styles,
      caches: this.caches,
      story,
      ...(cached === undefined ? {} : { previous: cached.projection }),
    });
    if (projected.isOk())
      this.storyProjections.set(key, {
        content: body.content,
        styles,
        theme,
        projection: projected.value,
      });
    return projected;
  }

  /**
   * Batches a fork of this session committed, in order, as one commit here:
   * they fold in turn, each settling at its own end, and undo as one step.
   */
  prepareBatches(
    state: EditorState,
    batches: CanonicalBatches,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const selected = this.projection.selectionAt(state);
    if (selected.isErr()) return selected;
    return this.prepareJournalledOps({
      state,
      batches,
      postSelection: selected.value,
    });
  }

  prepareOperations(
    state: EditorState,
    ops: readonly DocumentOp[],
  ): Result<CanonicalCommit, CanonicalSessionError> {
    if (ops.length === 0)
      return refuse("The operation batch is empty.", INVALID_REQUEST);
    const selected = this.projection.selectionAt(state);
    if (selected.isErr()) return selected;
    let preparedOps = ops;
    if (
      ops.every(
        (op) =>
          op.type === DOCUMENT_OP_TYPES.ADD_NOTE ||
          op.type === DOCUMENT_OP_TYPES.REMOVE_NOTE,
      )
    ) {
      const tracked: DocumentOp[] = [];
      let document = this.currentDocument;
      for (const op of ops) {
        if (
          op.type !== DOCUMENT_OP_TYPES.ADD_NOTE &&
          op.type !== DOCUMENT_OP_TYPES.REMOVE_NOTE
        )
          panic("A note operation batch contains only note operations.");
        const allocation = this.allocateIntentIds(
          document,
          {
            type: "replaceFragment",
            from: { ...op.at, offset: 0 },
            to: { ...op.at, offset: Number.MAX_SAFE_INTEGER },
            paragraphs: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "run",
                    content: [{ type: "break", breakType: "page" }],
                  },
                ],
              },
            ],
            openStart: 0,
            openEnd: 0,
          },
          this.leased?.lease,
        );
        if (allocation.isErr()) return refuseOp(allocation.error);
        const next = {
          ...op,
          ...(this.mode.type === "suggesting"
            ? {
                revision: {
                  id: allocation.value.revisionId,
                  author: this.mode.author,
                  date: new Date().toISOString(),
                },
              }
            : {}),
          newIds: allocation.value.newIds,
        } as const;
        if (ops.length > 1) {
          const applied = this.requireMutationOps().applyDocumentOp(
            cloneDocumentWithParagraphPropertySources(document),
            structuredClone(next),
          );
          if (applied.isErr()) return refuseOp(applied.error);
          document = applied.value.document;
        }
        tracked.push(next);
      }
      preparedOps = tracked;
    }
    const addedNotes = preparedOps.filter(
      (op) => op.type === DOCUMENT_OP_TYPES.ADD_NOTE,
    );
    // The caret follows the reference inserted at the selection's end, past every
    // reference the batch inserts at or before it in the same paragraph.
    const atSelection = addedNotes.find(({ at }) =>
      [selected.value.anchor, selected.value.head].some(
        (end) =>
          sameStory(at.story, end.story) &&
          at.blockId === end.blockId &&
          at.offset === end.offset,
      ),
    );
    const caret =
      atSelection === undefined
        ? undefined
        : {
            ...atSelection.at,
            offset:
              atSelection.at.offset +
              addedNotes.filter(
                ({ at }) =>
                  sameStory(at.story, atSelection.at.story) &&
                  at.blockId === atSelection.at.blockId &&
                  at.offset <= atSelection.at.offset,
              ).length,
          };
    const postSelection =
      addedNotes.length === preparedOps.length && caret !== undefined
        ? { type: "text" as const, anchor: caret, head: caret }
        : selected.value;
    const preDocument = this.currentDocument;
    return this.stage({
      state,
      batches: [preparedOps],
      selection: postSelection,
      origin: "input",
      history: "opened",
      onPublish: (inverse, version, shown) => {
        this.applied.push({
          entries: [
            {
              type: "applied",
              inverse,
              preSelection: selected.value,
              postSelection: shown,
              preDocument,
              postDocument: this.currentDocument,
              version,
              origin: "input",
              semantic: "structure",
              grouping: "isolated",
              time: Date.now(),
              boundary: this.groupingBoundary,
            },
          ],
          undo: { type: "entries" },
          preSelection: selected.value,
          postSelection: shown,
        });
        this.undone.length = 0;
      },
    });
  }

  /**
   * A step rebased over a remote edit keeps its inverse's preconditions, so
   * it may no longer apply. Such a step is dropped with every step beneath
   * it, which were recorded on top of what it would have restored.
   */
  private rebasedStepApplies(
    group: AppliedJournalGroup,
    ops: readonly DocumentOp[],
    stack: "undo" | "redo",
  ): Result<AppliedDocumentOp | undefined, CanonicalSessionError> {
    if (group.rebased !== true) return Result.ok(undefined);
    const applied = this.requireMutationOps().applyDocumentOps(
      this.currentDocument,
      ops,
    );
    if (applied.isOk()) return Result.ok(applied.value);
    const dropped =
      stack === "undo"
        ? { undo: this.applied.length, redo: 0 }
        : { undo: 0, redo: this.undone.length };
    if (stack === "undo") this.applied.length = 0;
    else this.undone.length = 0;
    this.reportHistoryDrop(dropped);
    return refuse(
      `The ${stack} step no longer applies after a remote edit: ${applied.error.message}`,
      STALE,
    );
  }

  /** Called with every history drop a remote edit causes; returns the unsubscribe. */
  onHistoryDrop(listener: (drop: CanonicalHistoryDrop) => void): () => void {
    this.historyDropListeners.add(listener);
    return () => {
      this.historyDropListeners.delete(listener);
    };
  }

  /**
   * Called with every commit once it is published, after the editor and its
   * plugins accepted the projection and the session's history recorded it;
   * returns the unsubscribe. A collaboration binding sends exactly these.
   */
  onCommitted(listener: (batch: CanonicalCommittedBatch) => void): () => void {
    this.committedListeners.add(listener);
    return () => {
      this.committedListeners.delete(listener);
    };
  }

  private reportHistoryDrop(drop: CanonicalHistoryDrop): void {
    if (drop.undo === 0 && drop.redo === 0) return;
    this.boundControls.dropSteps(drop);
    runEveryStep(
      [...this.historyDropListeners].map((listener) => () => {
        if (this.historyDropListeners.has(listener)) listener(drop);
      }),
    );
  }

  /**
   * Stage another actor's sequenced edit through the same path as a local
   * one. `change` is what the optimistic client reported: its ops apply to
   * this session's document, already rebased over the pending local batches.
   * Each batch applies by its kind, and the kind is trusted: an inverse batch
   * must come from a `createClient` change, since it may restore what an
   * edit may not make; every other batch is one the authority validated.
   * It journals no undo step and opens no undo group. The local undo and redo
   * steps are rebased over it; a step that no longer rebases is dropped with
   * every step beneath it and reported to `onHistoryDrop`, and a `replaced`
   * change drops them all. The selection moves by paragraph id and offset,
   * over a `replaced` change's `moves` when it has them. It waits while a composition is pending; any other refusal means this
   * session no longer follows the shared document.
   */
  prepareRemote(
    state: EditorState,
    change: ClientDocumentChange,
    story: OpStory = OP_STORIES.MAIN,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const projected = this.projectStory(story);
    if (projected.isErr()) return projected;
    const checked = this.checkState(state, projected.value);
    if (checked.isErr()) return checked;
    const { batches } = change;
    // As the client folded them, each by its kind: a recorded inverse may
    // restore what an edit may not make; every other batch applies strictly.
    const applied = this.requireMutationOps().applyClientBatches(
      this.currentDocument,
      batches,
    );
    if (applied.isErr()) return refuseOp(applied.error);
    const shown = projected.value.selectionAt(state);
    const before = shown.isOk() ? shown.value : this.currentSelection;
    // A replacement that only re-cut records moves positions as its rebased
    // change does: every selection moves over those batches.
    const movedOver =
      change.type === "replaced" && change.moves !== undefined
        ? change.moves
        : batches;
    const selection = this.requireMutationOps().remoteSelection({
      selection: before,
      over: movedOver,
      previous: this.currentDocument,
      document: applied.value.document,
      story,
    });
    const history = this.rebasedHistory(change, selection);
    // Each header, footer and note selection moves with the text as well.
    const storySelections = [...this.storySelections].flatMap(([key, held]) =>
      findStoryBody(applied.value.document, held.head.story) === undefined
        ? []
        : [
            [
              key,
              this.requireMutationOps().remoteSelection({
                selection: held,
                over: movedOver,
                previous: this.currentDocument,
                document: applied.value.document,
                story: held.head.story,
              }),
            ] as const,
          ],
    );
    return this.stage({
      state,
      story,
      batches: batches.map(({ ops }) => ops),
      selection,
      origin: "remote",
      history: "remote",
      stagedApplied: applied.value,
      previousProjection: projected.value,
      remote: batches.map(({ opId, kind }) => ({ opId, kind })),
      onPublish: () => {
        this.storySelections.clear();
        for (const [key, moved] of storySelections)
          this.storySelections.set(key, moved);
        // A batch shown in a story's own editor keeps the selection it shows.
        const shownStory = selection.head.story;
        if (
          shownStory !== OP_STORIES.MAIN &&
          findStoryBody(applied.value.document, shownStory) !== undefined
        )
          this.storySelections.set(storyProjectionKey(shownStory), selection);
        this.applied.splice(0, this.applied.length, ...history.applied);
        this.undone.splice(0, this.undone.length, ...history.undone);
        this.breakUndoGroup();
        this.reportHistoryDrop(history.dropped);
      },
    });
  }

  /**
   * Type again text a refused edit took with it, where the client followed
   * its place to: as its author typed it, directly or as their suggestion,
   * in the formatting it had, as a local edit and an undo step of its own.
   * Ends inside the returning pieces follow their offsets. Other ends
   * move over it as over text put in before them. What it
   * struck is struck again in the same batch, with ids of its own, so the room
   * takes both or neither.
   */
  prepareReturnedText(
    state: EditorState,
    { at, runs, author, struck = [] }: ReturningText,
    offsets?: { anchor: number | undefined; head: number | undefined },
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const projected = this.projectStory(OP_STORIES.MAIN);
    if (projected.isErr()) return projected;
    const checked = this.checkState(state, projected.value);
    if (checked.isErr()) return checked;
    const shown = projected.value.selectionAt(state);
    if (shown.isErr()) return shown;
    const mode: CanonicalSessionMode =
      author === undefined
        ? { type: "editing" }
        : { type: "suggesting", author };
    let document = this.currentDocument;
    let point = at;
    let batches: (readonly DocumentOp[])[] = [];
    let over: SequencedBatch[] = [];
    let edits: (OperationEffect & RecordedRevisionIds)[] = [];
    const record = (
      ops: readonly DocumentOp[],
      applied: AppliedDocumentOp,
    ): void => {
      const { inverse, touched, revisions, folded } = applied;
      document = applied.document;
      batches.push(ops);
      over.push({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "returned-text",
        actor: "returned-text",
        baseRev: over.length,
        revision: over.length + 1,
        ops,
      });
      edits.push({ inverse, touched, revisions, folded });
    };
    const edit = (
      intent: EditorIntent,
    ): Result<TextPosition, CanonicalSessionError> => {
      const typedAs = this.intentMode(document, intent, mode);
      if (typedAs.isErr()) return intentRefusal(typedAs.error);
      const compiled = this.requireMutationOps().compileEditorIntent(document, {
        intent,
        mode: typedAs.value,
      });
      if (compiled.isErr()) return intentRefusal(compiled.error);
      const { ops, selection: caret } = compiled.value;
      const applied =
        compiled.value.applied === undefined
          ? this.requireMutationOps().applyDocumentOps(document, ops)
          : Result.ok(compiled.value.applied);
      if (applied.isErr()) return intentRefusal(applied.error);
      record(ops, applied.value);
      return Result.ok(caret);
    };
    for (const { from, to } of struck) {
      const strike = edit({ type: "replaceText", from, to, text: "" });
      if (strike.isErr()) return strike;
    }
    if (
      batches
        .flat()
        .some(
          (op) =>
            op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
            op.revision === undefined,
        )
    )
      return refuse(
        "Text is struck again only as a suggestion.",
        INVALID_REQUEST,
      );
    for (const { text, formatting = {} } of runs) {
      const typed = edit({
        type: "replaceText",
        from: point,
        to: point,
        text,
        runProps: formatting,
      });
      if (typed.isErr()) return typed;
      point = typed.value;
    }
    if (struck.length > 0) {
      const ops = batches.flat();
      const applied = this.requireMutationOps().applyDocumentOps(
        this.currentDocument,
        ops,
      );
      if (applied.isErr()) return intentRefusal(applied.error);
      batches = [];
      over = [];
      edits = [];
      record(ops, applied.value);
    }
    const moved = (selection: CanonicalSelection): CanonicalSelection =>
      this.requireMutationOps().remoteSelection({
        selection,
        over,
        previous: this.currentDocument,
        document,
        story: selection.head.story,
        affinity: "after",
      });
    const selection = moved(shown.value);
    for (const end of ["anchor", "head"] as const) {
      const offset = offsets?.[end];
      if (
        offset === undefined ||
        shown.value.type !== "text" ||
        !sameStory(at.story, selection[end].story)
      )
        continue;
      selection[end] = {
        ...at,
        offset: Math.min(at.offset + offset, point.offset),
      };
      if (end === "anchor") delete selection.anchorSeam;
      else delete selection.headSeam;
    }
    const storySelections = [...this.storySelections].map(
      ([key, held]) => [key, moved(held)] as const,
    );
    const preDocument = this.currentDocument;
    return this.stage({
      state,
      batches,
      selection,
      origin: "input",
      history: "opened",
      typed: true,
      stagedApplied: {
        ...this.requireMutationOps().combineEditEffects(document, edits),
        ...combineRecordedRevisions(edits),
      },
      onPublish: (inverse, version, postSelection) => {
        for (const [key, held] of storySelections)
          this.storySelections.set(key, held);
        this.breakUndoGroup();
        const entry = {
          type: "applied",
          inverse,
          preSelection: shown.value,
          postSelection,
          preDocument,
          postDocument: this.currentDocument,
          version,
          origin: "input",
          semantic: "paste",
          grouping: "isolated",
          time: Date.now(),
          boundary: this.groupingBoundary,
        } as const satisfies AppliedJournalEntry;
        this.applied.push({
          entries: [entry],
          undo: { type: "entries" },
          preSelection: shown.value,
          postSelection,
        });
        this.undone.length = 0;
      },
    });
  }

  /** Both history stacks as they stand after `change`, top steps first rebased. */
  private rebasedHistory(
    change: ClientDocumentChange,
    fallback: CanonicalSelection,
  ): {
    applied: AppliedJournalGroup[];
    undone: UndoneJournalEntry[];
    dropped: CanonicalHistoryDrop;
  } {
    if (change.type === "replaced")
      return {
        applied: [],
        undone: [],
        dropped: { undo: this.applied.length, redo: this.undone.length },
      };
    const groups = this.applied.toReversed();
    const undo = this.requireMutationOps().rebaseHistorySteps({
      document: this.currentDocument,
      over: change.batches,
      fallback,
      steps: groups.map((group) => ({
        ops: undoOpsOf(group),
        before: group.postSelection,
        after: group.preSelection,
      })),
    });
    const applied = undo.flatMap((step, index): AppliedJournalGroup[] => {
      const group = groups.at(index);
      return group === undefined
        ? []
        : [
            {
              entries: group.entries,
              undo: { type: "replayed", inverse: step.ops },
              preSelection: step.after,
              postSelection: step.before,
              rebased: true,
            },
          ];
    });
    const undoneSteps = this.undone.toReversed();
    const redo = this.requireMutationOps().rebaseHistorySteps({
      document: this.currentDocument,
      over: change.batches,
      fallback,
      steps: undoneSteps.map(({ group, redoOps }) => ({
        ops: redoOps,
        before: group.preSelection,
        after: group.postSelection,
      })),
    });
    const undone = redo.flatMap((step, index): UndoneJournalEntry[] => {
      const entry = undoneSteps.at(index);
      return entry === undefined
        ? []
        : [
            {
              type: "undone",
              group: {
                ...entry.group,
                preSelection: step.before,
                postSelection: step.after,
                rebased: true,
              },
              redoOps: step.ops,
            },
          ];
    });
    return {
      applied: applied.toReversed(),
      undone: undone.toReversed(),
      dropped: {
        undo: groups.length - applied.length,
        redo: undoneSteps.length - undone.length,
      },
    };
  }

  prepareUndo(
    state: EditorState,
    story: OpStory = OP_STORIES.MAIN,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const group = this.applied.at(-1);
    if (group === undefined)
      return refuse("There is no canonical edit to undo.", INVALID_REQUEST);
    const ops = undoOpsOf(group);
    const rebased = this.rebasedStepApplies(group, ops, "undo");
    if (rebased.isErr()) return rebased;
    const propertySourceDocument =
      group.rebased === true ? undefined : group.entries.at(0)?.preDocument;
    return this.stage({
      state,
      story,
      batches: [ops],
      selection: group.preSelection,
      origin: "undo",
      history: "undo",
      // Undo restores a document the session held; locks judged the edit.
      admission: CANONICAL_ADMISSION.restage,
      ...(propertySourceDocument === undefined
        ? {}
        : { propertySourceDocument }),
      ...(rebased.value === undefined ? {} : { stagedApplied: rebased.value }),
      onPublish: (redoOps) => {
        this.applied.pop();
        this.undone.push({ type: "undone", group, redoOps });
        this.breakUndoGroup();
      },
    });
  }

  prepareRedo(
    state: EditorState,
    story: OpStory = OP_STORIES.MAIN,
  ): Result<CanonicalCommit, CanonicalSessionError> {
    const undone = this.undone.at(-1);
    if (undone === undefined)
      return refuse("There is no canonical edit to redo.", INVALID_REQUEST);
    const rebased = this.rebasedStepApplies(
      undone.group,
      undone.redoOps,
      "redo",
    );
    if (rebased.isErr()) return rebased;
    const propertySourceDocument =
      undone.group.rebased === true
        ? undefined
        : undone.group.entries.at(-1)?.postDocument;
    return this.stage({
      state,
      story,
      batches: [undone.redoOps],
      selection: undone.group.postSelection,
      origin: "redo",
      history: "redo",
      typed: undone.group.entries.every(({ semantic }) =>
        TYPED_SEMANTICS.has(semantic),
      ),
      // Redo applies again an edit the locks admitted on this document.
      admission: CANONICAL_ADMISSION.restage,
      ...(propertySourceDocument === undefined
        ? {}
        : { propertySourceDocument }),
      ...(rebased.value === undefined ? {} : { stagedApplied: rebased.value }),
      onPublish: (inverse) => {
        this.undone.pop();
        this.applied.push({
          entries: undone.group.entries,
          undo: { type: "replayed", inverse },
          preSelection: undone.group.preSelection,
          postSelection: undone.group.postSelection,
          ...(undone.group.rebased === true ? { rebased: true } : {}),
        });
        this.breakUndoGroup();
      },
    });
  }

  /**
   * The document after each of a commit's batches but the last, or none for a
   * commit that reaches no bound control and brings none in.
   */
  private documentsBetween(
    batches: CanonicalBatches,
    remote: StageOptions["remote"],
    isReached: boolean,
  ): Document[] {
    if (!isReached && !JSON.stringify(batches).includes(DATA_BINDING))
      return [];
    const documents: Document[] = [];
    let document = this.currentDocument;
    for (const [index, ops] of batches.slice(0, -1).entries()) {
      const kind = remote?.[index]?.kind ?? CLIENT_BATCH_KINDS.EDIT;
      ({ document } = this.requireMutationOps()
        .applyClientBatches(document, [{ kind, ops }])
        .unwrap());
      documents.push(document);
    }
    return documents;
  }

  private stage({
    state,
    batches,
    selection,
    origin,
    history,
    onPublish,
    propertySourceDocument,
    stagedApplied,
    story = OP_STORIES.MAIN,
    previousProjection,
    remote,
    typing,
    typed = false,
    admission = this.lockAdmission,
  }: StageOptions): Result<CanonicalCommit, CanonicalSessionError> {
    if (remote !== undefined && remote.length !== batches.length)
      panic("A remote commit names each of its batches.");
    const previous =
      previousProjection === undefined
        ? this.projectStory(story)
        : Result.ok(previousProjection);
    if (previous.isErr()) return previous;
    const checked = this.checkState(state, previous.value);
    if (checked.isErr()) return checked;
    const applied =
      stagedApplied === undefined
        ? this.requireMutationOps().applyDocumentBatches(
            this.currentDocument,
            batches,
          )
        : Result.ok(stagedApplied);
    if (applied.isErr()) return refuseOp(applied.error);
    if (applied.value.inverse.length === 0)
      return noChange("The intent makes no document change.");
    // Judged on the result, so every path into the session meets one rule.
    const locked = this.requireMutationOps().lockViolationBetween({
      before: this.currentDocument,
      after: applied.value.document,
      checkDrawings: origin === "input",
      admission,
    });
    if (locked !== null) return lockRefusal(locked);
    // Another author's edit is already part of the document.
    const inInstruction =
      origin === "remote"
        ? null
        : instructionViolationBetween({
            before: this.currentDocument,
            after: applied.value.document,
            admission,
          });
    if (inInstruction !== null)
      return refuse(instructionViolationMessage(inInstruction), {
        rule: CANONICAL_RULE.fieldInstruction,
      });
    if (propertySourceDocument !== undefined)
      applied.value.document = preservePropertySources({
        target: applied.value.document,
        source: propertySourceDocument,
        indentation: "restore",
      });
    const normalized = normalizeCanonicalListRendering(
      applied.value.document,
      this.caches.lists,
    );
    applied.value.document = normalized.document;
    // Undo meets the normalized document: a restore of whole parts (notes
    // an edit removed with their references) expects what it meets there.
    applied.value.inverse = this.requireMutationOps().inverseMeetingDocument(
      normalized.document,
      normalized.inverse.concat(applied.value.inverse),
    );
    // Judged on the result too: an edit may only introduce the ids its author leases.
    // Another actor's edit was judged against its own lease by the authority.
    const leaseJudgement =
      origin === "remote"
        ? this.leased?.admit(applied.value.document)
        : this.leased?.judge(applied.value.document);
    if (leaseJudgement?.type === "outside")
      return refuse(
        `The ${leaseJudgement.id.kind} id ${leaseJudgement.id.id} is outside this author's id lease.`,
        INVALID_REQUEST,
      );
    const changed = changedStories({
      document: applied.value.document,
      previous: this.currentDocument,
    });
    const unsupported = unsupportedEditReason({
      previous: this.currentDocument,
      document: applied.value.document,
      stories: changed,
    });
    if (unsupported !== null)
      return refuse(
        "The operations produce unsupported canonical story content.",
        editIssueGround(unsupported),
      );
    // Undo returns to a form the document had, and another author's edit is
    // already part of the document.
    if (
      origin === "input" &&
      leavesUnwritableBlock({
        previous: this.currentDocument,
        document: applied.value.document,
        stories: changed,
      })
    )
      return refuse(
        "The edit would leave a paragraph that cannot be saved.",
        INVALID_REQUEST,
      );
    applied.value.document = preservePropertySources({
      target: applied.value.document,
      source: this.currentDocument,
      stories: changed,
    });
    if (propertySourceDocument !== undefined)
      applied.value.document = preservePropertySources({
        target: applied.value.document,
        source: propertySourceDocument,
      });
    const { document: ownedDocument, remembered } = preserveOwnedSources({
      owners: this.sourceOwners,
      previous: this.currentDocument,
      target: applied.value.document,
    });
    applied.value.document = ownedDocument;
    const projectedStory = findStoryBody(applied.value.document, story)
      ? story
      : OP_STORIES.MAIN;
    const projected = project({
      document: applied.value.document,
      styles: this.styles,
      caches: this.caches,
      story: projectedStory,
      previous: sameStory(projectedStory, OP_STORIES.MAIN)
        ? this.currentProjection
        : previous.value,
    });
    if (projected.isErr()) return projected;
    const bodyProjection = (() => {
      if (sameStory(projectedStory, OP_STORIES.MAIN)) return projected;
      if (batches.some((ops) => ops.some(operationChangesBodyProjection)))
        return project({
          document: applied.value.document,
          styles: this.styles,
          caches: this.caches,
          previous: this.currentProjection,
        });
      return Result.ok(this.currentProjection);
    })();
    if (bodyProjection.isErr()) return bodyProjection;
    const transaction = state.tr;
    const before = state.doc;
    const after = projected.value.doc;
    const retainedTokens = new Set<string>();
    const retainPropertyOwner = (node: PMNode): boolean => {
      if (node.type.name !== "paragraph") return true;
      const id = node.attrs["paraId"];
      const token = getProseParagraphPropertySourceToken(node);
      const owner =
        typeof id === "string" ? previous.value.paragraph(id) : undefined;
      if (
        typeof token === "string" &&
        owner !== undefined &&
        getProseParagraphPropertySourceToken(owner.node) === token
      )
        retainedTokens.add(token);
      return false;
    };
    const retainPropertyOwnersIn = (node: PMNode): void => {
      if (retainPropertyOwner(node)) node.descendants(retainPropertyOwner);
    };
    let prefix = 0;
    let from = 0;
    while (
      prefix < before.childCount &&
      prefix < after.childCount &&
      before.child(prefix).eq(after.child(prefix))
    ) {
      from += before.child(prefix).nodeSize;
      prefix += 1;
    }
    let oldEnd = before.childCount;
    let newEnd = after.childCount;
    let to = before.content.size;
    while (
      oldEnd > prefix &&
      newEnd > prefix &&
      before.child(oldEnd - 1).eq(after.child(newEnd - 1))
    ) {
      oldEnd -= 1;
      newEnd -= 1;
      to -= before.child(oldEnd).nodeSize;
    }
    if (oldEnd !== prefix || newEnd !== prefix) {
      const replacement: PMNode[] = [];
      for (let index = prefix; index < newEnd; index += 1)
        replacement.push(after.child(index));
      transaction.replaceWith(from, to, Fragment.fromArray(replacement));
      replacement.forEach(retainPropertyOwnersIn);
    }
    if (!transaction.doc.eq(projected.value.doc)) {
      transaction.replaceWith(
        0,
        transaction.doc.content.size,
        projected.value.doc.content,
      );
      after.forEach(retainPropertyOwnersIn);
    }
    // Replacing a projected block does not replace the existing owners of
    // its paragraphs. New paragraphs and copies claim no previous token.
    markParagraphPropertySourceTransfers(
      transaction,
      [...retainedTokens].map((selectedToken) => ({
        displacedToken: null,
        selectedToken,
      })),
    );
    // The document node's own attributes hold what the last section starts with.
    for (const [name, value] of Object.entries(projected.value.doc.attrs)) {
      if (transaction.doc.attrs[name] !== value) {
        transaction.setDocAttribute(name, value);
      }
    }
    if (
      sameStory(selection.anchor.story, projectedStory) &&
      sameStory(selection.head.story, projectedStory)
    ) {
      if (
        !restoreCanonicalSelection({
          transaction,
          projection: projected.value,
          selection,
          unavailable: { type: "near", anchor: state.selection.anchor },
        })
      )
        return refuse(
          "Canonical history cannot restore the selected inline atom.",
          INTERNAL,
        );
    }
    // History keeps what this publish shows, so the selection shown is one
    // an address places exactly; see `placeShownSelection`.
    const shown =
      (sameStory(selection.anchor.story, projectedStory) &&
      sameStory(selection.head.story, projectedStory)
        ? placeShownSelection(transaction, projected.value)
        : undefined) ?? selection;
    // The transaction now ends on a document equal to the projection.
    const held = projected.value.heldAs(transaction.doc);
    const heldBody =
      bodyProjection.value === projected.value ? held : bodyProjection.value;
    transaction.setMeta(CANONICAL_PROJECTION_META, {
      type: "canonical",
      origin,
      version: this.version + 1,
    });
    transaction.setMeta("addToHistory", false);
    const baseVersion = this.version;
    const baseBoundary = this.groupingBoundary;
    authorizedProjections.set(transaction, {
      session: this,
      version: baseVersion,
      doc: projected.value.doc,
    });
    return Result.ok({
      transaction,
      batches,
      document: applied.value.document,
      projection: held,
      bodyProjection: heldBody,
      selection,
      touched: applied.value.touched,
      version: baseVersion + 1,
      origin,
      history,
      publish: () => {
        if (this.isComposing || this.groupingBoundary !== baseBoundary)
          return refuse(
            "The staged canonical commit crossed a composition or selection boundary.",
            STALE,
          );
        if (this.version !== baseVersion)
          return refuse("The staged canonical commit is stale.", STALE);
        if (!isCanonicalProjectionTransaction(transaction, this)) {
          return refuse(
            "The staged canonical projection was changed after preparation.",
            HOST_TRANSACTION,
          );
        }
        for (const blockId of applied.value.touched.inserted)
          this.allocatedBlockIds.add(blockId.toUpperCase());
        for (const ops of batches)
          for (const op of ops) {
            if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK)
              this.allocatedBlockIds.add(op.newBlockId.toUpperCase());
            if (op.type === DOCUMENT_OP_TYPES.ADD_NOTE) {
              for (const blockId of paragraphIdsIn(op.note.content))
                this.allocatedBlockIds.add(blockId.toUpperCase());
            }
          }
        this.advanceBlockId();
        this.rememberSources(remembered);
        if (projectedStory !== OP_STORIES.MAIN) {
          const body = findStoryBody(applied.value.document, projectedStory);
          if (body === undefined)
            panic("A staged story projection lost its source.");
          this.storyProjections.set(storyProjectionKey(projectedStory), {
            content: body.content,
            styles: applied.value.document.package.styles,
            theme: applied.value.document.package.theme,
            projection: held,
          });
        }
        this.currentSelection = selection;
        const selectedStory = selection.head.story;
        if (selectedStory !== OP_STORIES.MAIN)
          this.storySelections.set(
            storyProjectionKey(selectedStory),
            selection,
          );
        for (const [key, kept] of this.storySelections)
          if (
            findStoryBody(applied.value.document, kept.head.story) === undefined
          )
            this.storySelections.delete(key);
        this.boundControls.record(
          this.currentDocument,
          applied.value.document,
          history,
          batches.length > 1
            ? (isReached) => this.documentsBetween(batches, remote, isReached)
            : undefined,
        );
        this.currentDocument = applied.value.document;
        packageParagraphIdIndex(this.currentDocument.package);
        this.currentProjection = heldBody;
        if (leaseJudgement?.type === "allowed")
          this.leased?.commit(leaseJudgement.census, [
            ...leaseJudgement.ids,
            ...(origin === "remote" ? [] : namedRevisionIds(batches)),
          ]);
        // Save changes are cumulative against the save baseline, including
        // undo/redo, and against a pending one from its version on. They are
        // published with the model, never with a staged projection.
        const pending = this.pendingSaveBaseline;
        for (const ids of [
          applied.value.touched.modified,
          applied.value.touched.inserted,
          applied.value.touched.removed,
        ]) {
          for (const id of ids) {
            this.saveTouched.add(id);
            this.touchedSinceOpen.add(id);
            pending?.touched.add(id);
          }
        }
        // Comment operations touch only the comments part, and header and
        // footer edits only their own parts: both keep the paragraph splice
        // path. Every other operation that inserts or removes blocks, or
        // changes package parts or a note, invalidates it.
        const bodyOps = batches
          .flat()
          .filter(
            (op) =>
              !COMMENT_OPERATION_TYPES.has(op.type) && !editsHeaderFooter(op),
          );
        if (
          bodyOps.some(operationChangesStructure) ||
          bodyOps.some(operationChangesPackage) ||
          (bodyOps.length > 0 &&
            (applied.value.touched.inserted.length > 0 ||
              applied.value.touched.removed.length > 0))
        ) {
          this.saveStructure = "changed";
          if (pending) pending.structure = "changed";
        }
        this.currentVersion = baseVersion + 1;
        onPublish(applied.value.inverse, this.currentVersion, shown);
        const committed: CanonicalCommittedBatch = {
          batches: batches.map((ops, index) => {
            const named = remote?.[index];
            return named === undefined
              ? { opId: this.newOpId(), kind: CLIENT_BATCH_KINDS.EDIT, ops }
              : { opId: named.opId, kind: named.kind, ops };
          }),
          inverse: applied.value.inverse,
          version: this.currentVersion,
          origin,
          ...(typed ? { typed } : {}),
        };
        if (typing !== undefined) {
          recordCanonicalTyping(committed, transaction, {
            typing,
            baseVersion,
          });
        }
        runEveryStep(
          [...this.committedListeners].map((listener) => () => {
            if (this.committedListeners.has(listener)) listener(committed);
          }),
        );
        return Result.ok(undefined);
      },
    });
  }
}

export type { CanonicalProjection, CanonicalSession };
/** Project one story, reusing what the caches kept when they are given. */
export { project as projectCanonicalStory };

export const createDeferredCanonicalSession = (
  document: ReadonlyDocument,
  styles?: DeepReadonly<StyleDefinitions> | null,
  options: CanonicalSessionOptions = {},
): Result<CanonicalSession, CanonicalSessionError> =>
  seedCanonicalSession(
    cloneDocumentWithParagraphPropertySources(document),
    styles,
    options,
  );

/**
 * {@link createCanonicalSession} on a document the caller hands over: no one
 * else writes its model again, so the session reads the model without a copy,
 * and never writes a document it reads. The package's bytes are the one part
 * a host may still hold and hand on, or transfer away, so the session keeps a
 * copy of them, with what the package registries keep for them.
 */
export const createDeferredCanonicalSessionTaking = (
  document: ReadonlyDocument,
  styles?: DeepReadonly<StyleDefinitions> | null,
  options: CanonicalSessionOptions = {},
): Result<CanonicalSession, CanonicalSessionError> =>
  seedCanonicalSession(
    withOwnPackageBytes(readModel(document)),
    styles,
    options,
  );

const withOwnPackageBytes = (document: Document): Document => {
  if (document.originalBuffer === undefined) return document;
  const owned: Document = {
    ...document,
    originalBuffer: document.originalBuffer.slice(0),
  };
  copyDocumentParagraphPropertySourceContract(owned, document);
  copyHeaderFooterPackageBaselines(owned, document);
  copyNormalizedSourceParts(owned, document);
  return owned;
};

const seedCanonicalSession = (
  owned: Document,
  styles: DeepReadonly<StyleDefinitions> | null | undefined,
  { idLease, newOpId, mutationOps, lockAdmission }: CanonicalSessionOptions,
  saveSource?: CanonicalSession,
): Result<CanonicalSession, CanonicalSessionError> => {
  if (idLease && isProtectedDocument(owned))
    return refuse(PROTECTED_READ_ONLY, INVALID_REQUEST);
  const source = normalizeCanonicalSource(owned);
  const unsupported = unsupportedSeedReason(source.document);
  // A document the reader wrote never holds one: it keeps loose field markup
  // as preserved XML and writes tabs and breaks as their own elements. Like
  // a document `validateOpsDocument` refuses, it is not one to open.
  if (unsupported !== null) return refuse(unsupported.message, INVALID_REQUEST);
  const identified = preservePropertySourcesWholeStories({
    target: normalizeForOps(source.document),
    source: owned,
  });
  const validated = validateOpsDocument(identified);
  if (validated.isErr()) return refuseOp(validated.error);
  const caches = newStoryProjectionCaches();
  const normalized = preservePropertySourcesWholeStories({
    target: normalizeCanonicalListRendering(identified, caches.lists).document,
    source: owned,
  });
  carryDrawingCaptures(owned, normalized);
  const projected = project({
    document: normalized,
    styles,
    caches,
    deferInline: true,
  });
  if (projected.isErr()) return projected;
  if (isProtectedDocument(owned)) protectDocument(normalized);
  return Result.ok(
    new CanonicalSession({
      document: normalized,
      projection: projected.value,
      styles,
      sourceBlocks: blockRestores({ read: owned, identified, normalized }),
      sourceRestores: canonicalSourceRestores(normalized, source.normalized),
      saveSource,
      caches,
      idLease,
      newOpId,
      mutationOps,
      lockAdmission,
    }),
  );
};

const hasDeletedParagraphMark = (node: PMNode): boolean => {
  const mark: unknown = node.attrs["pPrMark"];
  return (
    typeof mark === "object" &&
    mark !== null &&
    "kind" in mark &&
    (mark.kind === "del" || mark.kind === "moveFrom")
  );
};

/** Visible graphemes concatenate across retained deletions and deleted paragraph marks. */
const visibleDeletionContext = (state: EditorState) => {
  const { selection } = state;
  const paragraphDepth = selection.$from.depth;
  const containerDepth = paragraphDepth - 1;
  if (
    containerDepth < 0 ||
    selection.$from.node(paragraphDepth).type.name !== "paragraph"
  )
    return refuse(
      "Canonical deletion requires a caret inside a paragraph.",
      INVALID_REQUEST,
    );
  const container = selection.$from.node(containerDepth);
  const containerStart = selection.$from.start(containerDepth);
  const index = selection.$from.index(containerDepth);
  let first = index;
  while (first > 0 && hasDeletedParagraphMark(container.child(first - 1)))
    first -= 1;
  let last = index;
  while (
    last + 1 < container.childCount &&
    hasDeletedParagraphMark(container.child(last))
  )
    last += 1;
  let text = "";
  const physicalStarts: number[] = [];
  const physicalEnds: number[] = [];
  let visibleOffset = 0;
  let issue: CanonicalSessionError | undefined;
  container.forEach((paragraph, paragraphOffset, paragraphIndex) => {
    if (paragraphIndex < first || paragraphIndex > last) return;
    const native = canonicalNativeCells(paragraph);
    // The session projected this paragraph: every node in it has a policy.
    if (native.isErr()) {
      issue = new CanonicalSessionError({
        ground: INTERNAL,
        reason: "refused",
        message: native.error.message,
      });
      return;
    }
    for (const cell of native.value) {
      // A comment's reference mark stays when the text around it goes, so a
      // character deletion passes over it as it does over range markers.
      if (
        cell.type === "zeroWidth" ||
        (cell.type === "unit" && cell.node.type.name === "commentReference") ||
        cell.node.marks.some((mark) => mark.type.name === "deletion")
      )
        continue;
      const value = cell.type === "text" ? cell.text : "\uFFFC";
      const from = containerStart + paragraphOffset + 1 + cell.from;
      const to = containerStart + paragraphOffset + 1 + cell.to;
      if (cell.type !== "text" && outsideGroupDrawing(state.doc, from) !== from)
        continue;
      // A group drawing's picture shows the text box anchors after it: they
      // are one character, which ends past the last of them.
      const end =
        cell.type === "text" ? to : outsideGroupDrawing(state.doc, to);
      if (
        cell.type !== "text" &&
        selection.from > from &&
        selection.from < to
      ) {
        issue = new CanonicalSessionError({
          ground: INVALID_REQUEST,
          reason: "refused",
          message: "Character deletion cannot start inside an inline atom.",
        });
        return;
      }
      for (let unit = 0; unit < value.length; unit += 1) {
        const position = from + (cell.type === "text" ? unit : 0);
        physicalStarts.push(position);
        text += value.charAt(unit);
        physicalEnds.push(cell.type === "text" ? position + 1 : end);
        if (position < selection.from) visibleOffset += 1;
      }
    }
  });
  return issue === undefined
    ? Result.ok({ text, physicalStarts, physicalEnds, visibleOffset })
    : Result.err(issue);
};

export const isCanonicalJoinBoundary = (
  state: EditorState,
  direction: "backward" | "forward",
): boolean => {
  if (!(state.selection instanceof TextSelection) || !state.selection.empty)
    return false;
  const context = visibleDeletionContext(state);
  if (context.isErr()) return false;
  const { text, visibleOffset } = context.value;
  return visibleOffset === (direction === "backward" ? 0 : text.length);
};

/** Native character deletion consumes one whole visible grapheme. */
export const deletionRange = (
  state: EditorState,
  direction: "backward" | "forward",
): Result<{ from: number; to: number }, CanonicalSessionError> => {
  const { selection } = state;
  if (
    selection instanceof NodeSelection &&
    selection.node.isInline &&
    selection.node.isAtom &&
    selection.node.type.name !== "noteMarker"
  )
    return Result.ok({ from: selection.from, to: selection.to });
  if (selection instanceof CellSelection)
    return Result.ok({ from: selection.from, to: selection.to });
  if (selection instanceof AllSelection)
    return Result.ok(canonicalSelectionRange(state));
  if (!(selection instanceof TextSelection))
    return refuse(
      "Canonical deletion requires text, an inline atom, or the whole document selection.",
      INVALID_REQUEST,
    );
  if (!selection.empty)
    return Result.ok({ from: selection.from, to: selection.to });
  const parent = selection.$from.parent;
  const offset = selection.$from.parentOffset;
  const adjacent =
    direction === "backward"
      ? parent.childBefore(offset).node
      : parent.childAfter(offset).node;
  if (adjacent?.type.name === "noteMarker")
    return refuse(
      "Automatic note marks cannot be deleted as characters.",
      INVALID_REQUEST,
    );
  const context = visibleDeletionContext(state);
  if (context.isErr()) return context;
  const { text, physicalStarts, physicalEnds, visibleOffset } = context.value;
  if (splitsSurrogatePair(text, visibleOffset))
    return refuse(
      "The deletion would split a surrogate pair.",
      INVALID_REQUEST,
    );
  if (splitsGraphemeCluster(text, visibleOffset))
    return refuse(
      "Character deletion requires a caret at a grapheme boundary.",
      INVALID_REQUEST,
    );
  if (
    (direction === "backward" && visibleOffset === 0) ||
    (direction === "forward" && visibleOffset === text.length)
  )
    return refuse(
      "There is no visible character to delete in this paragraph.",
      INVALID_REQUEST,
    );
  let boundary = visibleOffset + (direction === "backward" ? -1 : 1);
  while (splitsGraphemeCluster(text, boundary))
    boundary += direction === "backward" ? -1 : 1;
  const from = physicalStarts.at(
    direction === "backward" ? boundary : visibleOffset,
  );
  const to = itemBefore(
    physicalEnds,
    direction === "backward" ? visibleOffset : boundary,
  );
  if (from === undefined || to === undefined)
    panic("Canonical deletion lost a grapheme boundary.");
  return Result.ok({ from, to });
};

type MeasuredDeletionRangeOptions = {
  state: EditorState;
  measured: { from: number; to: number };
  direction: "backward" | "forward";
};

/**
 * The deletion a browser measured (by word or by line) as the visible
 * characters its range covers whole, in the caret's paragraph: from the first
 * such character's start to the last one's end. Zero-width anchors at the
 * range's edges stay, as they do beside a plain character deletion; an inline
 * atom only partly covered stays; `null` when the range covers no visible
 * character. A group drawing's text box anchors, which the browser does not
 * show, belong to its picture: a deletion reaching back into them from the
 * caret takes the picture, and one forward from them, or over a selection
 * starting among them, starts past them.
 */
export const measuredDeletionRange = ({
  state,
  measured,
  direction,
}: MeasuredDeletionRangeOptions): Result<
  { from: number; to: number } | null,
  CanonicalSessionError
> => {
  const context = visibleDeletionContext(state);
  if (context.isErr()) return context;
  const { physicalStarts, physicalEnds } = context.value;
  const { selection } = state;
  // Only a deletion reaching back from a caret takes the picture before the
  // anchors it starts among; one over a selection takes what it covers.
  const covered =
    direction === "backward" &&
    (selection.empty || measured.from < selection.from)
      ? backwardRangeAcrossGroupDrawings(state.doc, measured)
      : rangeAcrossGroupDrawings(state.doc, measured);
  let from: number | undefined;
  let to: number | undefined;
  for (const [unit, start] of physicalStarts.entries()) {
    const end = physicalEnds.at(unit);
    if (end === undefined)
      panic("Canonical deletion lost a visible character's end.");
    if (start < covered.from || end > covered.to) continue;
    from ??= start;
    to = end;
  }
  if (from === undefined || to === undefined) return Result.ok(null);
  let noteMarkers = 0;
  state.doc.nodesBetween(from, to, (node) => {
    if (node.type.name === "noteMarker") noteMarkers += 1;
  });
  if (noteMarkers > 0)
    return refuse(
      "Automatic note marks cannot be deleted as characters.",
      INVALID_REQUEST,
    );
  return Result.ok({ from, to });
};

export const createCanonicalSession = (
  document: ReadonlyDocument,
  styles?: DeepReadonly<StyleDefinitions> | null,
  options: CanonicalSessionOptions = {},
): Result<CanonicalSession, CanonicalSessionError> =>
  createDeferredCanonicalSession(document, styles, {
    ...options,
    mutationOps: options.mutationOps ?? DEFAULT_CANONICAL_MUTATION_OPS,
  });

export const createCanonicalSessionTaking = (
  document: ReadonlyDocument,
  styles?: DeepReadonly<StyleDefinitions> | null,
  options: CanonicalSessionOptions = {},
): Result<CanonicalSession, CanonicalSessionError> =>
  createDeferredCanonicalSessionTaking(document, styles, {
    ...options,
    mutationOps: options.mutationOps ?? DEFAULT_CANONICAL_MUTATION_OPS,
  });
