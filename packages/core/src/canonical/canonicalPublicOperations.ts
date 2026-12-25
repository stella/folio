/** Public batches compile against the read projection; only the canonical journal publishes. */
import {
  type InferOk,
  panic,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";
import { Mark, type Node as PMNode, type ResolvedPos } from "prosemirror-model";
import { EditorState } from "prosemirror-state";
import { TableMap } from "prosemirror-tables";

import { commentAuthorIssue, trackedChangeAuthorIssue } from "@stll/docx-core";
import {
  type BlockContent,
  CONTENT_CONTROL_LOCK,
  lockedControlMessage,
  MAX_REVISION_ID,
  paragraphNumberingReference,
  type Table,
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
} from "@stll/docx-core/model";
import {
  applyDocumentOps,
  blockCommentRetirement,
  combineRecordedRevisions,
  compileEditorIntent,
  createEditorIntentIdAllocator,
  defaultInsertionGap,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  DocumentOpRefusal,
  documentStories,
  type EditorIntent,
  editorParagraphGroupsThroughTextBoxes,
  findStoryBody,
  freshCommentId,
  gapOutsideExhaustedComments,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
  type IdBlock,
  idKey,
  type IdLease,
  isBlockBoundary,
  isCommentAnchorCarrierType,
  joinPropertyChangeLink,
  locateParagraphThroughTextBoxes,
  type NewListInstance,
  noteDeletionOps,
  OP_STORIES,
  type OpStory,
  packageHoldsRevisionId,
  packageResourcesOpOf,
  type ParagraphAbsorption,
  paragraphHoldsContent,
  paragraphHoldsContentOnceAccepted,
  paragraphLength,
  type ParagraphPropsPatch,
  paragraphsThroughTextBoxes,
  paragraphVisibleTextRuns,
  pendingSuggestionIdsIn,
  receiverTakesBlock,
  type RecordedRevisionIds,
  revisionSpan,
  type RunPropsPatch,
  sharedSpaceIds,
  type TableInsertionPoint,
  type TextPosition,
  TYPED_TEXT_FORMATTING,
} from "@stll/docx-core/ops";

import { SUGGESTED_SUPPORTED_OPERATION_TYPES } from "../ai-edits/applyTypes";
import {
  blockContentHash,
  editingBookmarksOf,
} from "../ai-edits/blockContentHash";
import { describeCharacterSplit } from "../ai-edits/character-boundaries";
import {
  buildCleanBlockText,
  resolveCleanTextRange,
} from "../ai-edits/clean-text";
import { directJoinSurvivor } from "../ai-edits/directJoin";
import {
  type ClaimedEdit,
  editClaim,
  isInsertedPPrMark,
} from "../ai-edits/editClaims";
import {
  createExistingRevisionGuard,
  EXISTING_REVISION_CONFLICT_MESSAGE,
} from "../ai-edits/existingRevisions";
import {
  hasInlineEmphasis,
  type InlineEmphasisRun,
  parseInlineEmphasisRuns,
  stripInlineEmphasisMarkers,
} from "../ai-edits/inline-emphasis";
import {
  compileMarkdownInsertion,
  type MarkdownParagraph,
} from "../ai-edits/markdownInsertion";
import {
  BACKGROUND_MARK_NAMES,
  changesFromSegments,
  cutAroundRepeatedSeparators,
  planReplacementChanges,
  planTextChanges,
  touchedBackgroundStretches,
} from "../ai-edits/minimal-replacement";
import { createBatchListMinter } from "../ai-edits/newListNumbering";
import {
  cutsIntoNoteReference,
  endsWithNoteReference,
  noteReferenceEditsAllowed,
  type NoteReferenceLabels,
  noteReferenceSpansWithin,
  segmentsAroundNoteReferences,
} from "../ai-edits/note-references";
import {
  JOIN_CAUSES,
  joinedParagraphIdentity,
} from "../ai-edits/paragraphIdentity";
import {
  firstParagraphJoiningTable,
  inDeletedTablePart,
  insertionAfterPendingBreak,
  joinStopsAtTableAfter,
  PENDING_BREAK_TABLE_REFUSAL,
  PENDING_JOIN_INSERTION_REFUSAL,
  pendingJoinParagraphs,
  pendingMarkEditOf,
  pendingMarkEditRefusal,
  wordsJoinedIntoNone,
} from "../ai-edits/pendingJoin";
import { rangeCommentIdsCoveredOutsideBlock } from "../ai-edits/read";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import {
  applyTableRowInsertion,
  describeUnplacedCellTexts,
  findTableColumnInsertion,
  findTableRowInsertion,
  getInsertedPhysicalColumnRows,
  splitCellParagraphTexts,
} from "../ai-edits/table-row-column-mutations";
import {
  findEnclosingTableCell,
  findEnclosingTableRow,
  findOutermostTableBoundary,
  someCellBordersColumn,
  someCellStartsAtColumn,
  type TableRectangle,
  tableRectangleCutsMergedCell,
} from "../ai-edits/table-targets";
import { tableFromTemplate } from "../ai-edits/table-template";
import {
  supportsTableInsertionMode,
  type TableInsertionOperation,
} from "../ai-edits/tableInsertionModes";
import {
  buildSignatureTableNode,
  buildTableNode,
} from "../ai-edits/tableNodes";
import type {
  FolioAIBlockParagraphProperties,
  FolioAIEditNormalization,
  FolioAIEditParagraphIdentity,
  FolioAIEditSkipReason,
  FolioAIEditSnapshot,
  FolioAIListNumbering,
  FolioAIParagraphIndentation,
  FolioAIParagraphSpacing,
} from "../ai-edits/types";
import {
  createOperationHeadingStyles,
  findUndefinedOperationReference,
  styleDefinitionLookup,
} from "../ai-edits/undefinedReferences";
import { wordDiffSessionFromOptions } from "../ai-edits/word-diff";
import type { FolioContentStatedNumbering } from "../compare/content-types";
import {
  type ApplyFolioDocumentOperationsOptions,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatch,
  type FolioDocumentOperationResult,
  type FolioDocumentOperationStory,
  type FolioDocumentOperationUndoHandle,
  type FolioDocumentOperationUndoResult,
  getFolioDocumentOperationIssues,
  getFolioDocumentOperationReceiptsForStory,
  parseFolioDocumentOperationBatch,
  withDistinctSuggestionIds,
} from "../document-operations";
import { paragraphFormattingWithAuthoredIndentation } from "../docx/paragraphPropertySource";
import { canonicalOperationStagingAccess } from "../internal/canonicalOperationStaging";
import {
  anchoredTextBoxId,
  blockWithItsTextBoxesBefore,
  endOfParagraphWithItsTextBoxes,
  standsBesideBlocks,
} from "../prosemirror/anchoredTextBoxes";
import {
  expectRunPropertyChangeMarkAttrs,
  expectTableAttrs,
} from "../prosemirror/attrs";
import { tableAnchor } from "../prosemirror/canonicalTableCommands";
import {
  isCommentRangeBoundaryNode,
  readCommentRangeBoundaryMarker,
} from "../prosemirror/commentRangeBoundaryAttrs";
import {
  standaloneTableRowsFromProseMirror,
  tableAttrsToFormatting,
} from "../prosemirror/conversion/fromProseDoc";
import { insertionGap } from "../prosemirror/insertionGaps";
import { ensureParaIdsInDoc } from "../prosemirror/paraIds";
import { forEachAnnotationIdInDoc } from "../prosemirror/plugins/revisionIds";
import { surveyAcceptedReplacedAnnotations } from "../prosemirror/replacedAnnotations";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import { insertedColumnWidth } from "../prosemirror/tableGridMutation";
import {
  holdsOnlyInsertedContent,
  isDeletedPPrMark,
  markGoesWhenAccepted,
  paragraphGoes,
  tableGoes,
} from "../prosemirror/tableRunIn";
import { paragraphContentOf } from "../prosemirror/zeroWidthAnchors";
import { createStyleEngine, type StyleEngine } from "../style-engine";
import {
  CANONICAL_CONDITION,
  CANONICAL_RULE,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type {
  Document,
  Paragraph,
  ParagraphFormatting,
  Run,
  StyleDefinitions,
  TextFormatting,
} from "../types/document";
import { readModel } from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import {
  canonicalCommentBody,
  compileCanonicalComments,
} from "./canonicalComments";
import { compilerRefusalSkip } from "./canonicalCompilerRefusal";
import { insertedCommentRange } from "./canonicalInsertedCommentRange";
import { paragraphsPutIn } from "./canonicalInsertedParagraphs";
import {
  CANONICAL_ADMISSION,
  lockViolationBetween,
} from "./canonicalLockGuard";
import { groundForDocumentOpRefusal } from "./canonicalRefusalGrounds";
import type {
  CanonicalCommit,
  CanonicalProjection,
  CanonicalSession,
} from "./canonicalSession";
import { verifyTrackedOperations } from "./canonicalTrackedBatchFidelity";
import { findCommentAnchorParagraph } from "./commentAnchorParagraph";
import { controlEdgesAt } from "./controlEdges";
import type { BatchAppliedIdentity } from "./listedBatch/address";
import {
  commitListedBatch,
  type CommitListedBatchOptions,
} from "./listedBatch/commit";
import {
  type AppliedStepOutcome,
  runListedBatch,
  type RunListedBatchOptions,
  type RunListedBatchResult,
} from "./listedBatch/run";
import { indentationAsRead, spacingSidesAsRead } from "./paragraphPatchAsRead";
import { replacementRunSources } from "./replacementRunSources";

type OperationClaimOptions = {
  operation: FolioDocumentOperation;
  intents: readonly EditorIntent[];
  from: number;
  to: number;
  projection: CanonicalProjection;
  tracked: boolean;
};

/** The target an operation edits, as existing revisions are checked against it. */
const operationClaim = ({
  operation,
  intents,
  from,
  to,
  projection,
  tracked,
}: OperationClaimOptions): ReturnType<typeof editClaim> => {
  const blockId =
    operation.type === "replaceRange" ||
    operation.type === "formatRange" ||
    operation.type === "commentOnRange"
      ? operation.range.blockId
      : operation.blockId;
  const paragraph =
    projection.paragraph(blockId) ??
    panic("A batch operation lost its paragraph", { id: operation.id });
  const { doc } = projection;
  const block = paragraph.start - 1;
  const claim = (item: ClaimedEdit) => editClaim({ item, doc });
  /**
   * The block gap an insertion at `from` lands in, as every other claim names
   * block boundaries: past the paragraph's node and its text boxes, or before
   * it, when `from` is a text position at its end or start.
   */
  const gapAt = (side: "before" | "after") => {
    const $from = doc.resolve(from);
    if (!$from.parent.isTextblock) return from;
    return side === "after"
      ? endOfParagraphWithItsTextBoxes(doc, $from.before())
      : $from.before();
  };
  const row = () =>
    findEnclosingTableRow(doc, block) ??
    panic("A resolved table operation lost its source row", {
      id: operation.id,
    });
  const tableOperations = intents.flatMap((intent) =>
    intent.type === "table" ? [intent.operation] : [],
  );
  switch (operation.type) {
    case "replaceInBlock":
    case "replaceRange":
    case "deleteNote":
      return claim({ type: "text", block, from, to });
    case "splitBlock":
      return claim({ type: "split", block, from, to });
    case "formatRange":
    case "commentOnRange":
    case "commentOnBlock":
      return claim({ type: "annotation", block, from, to });
    case "replaceBlock":
      return claim(
        intents.some((intent) => intent.type === "replaceText")
          ? { type: "rewriteBlock", block }
          : { type: "paragraphProperties", block },
      );
    case "setBlockParagraphProperties":
      return claim({ type: "paragraphProperties", block });
    case "mergeBlockWithNext": {
      const join =
        intents.find((intent) => intent.type === "joinParagraphs") ??
        panic("A resolved merge lost its join intent");
      const next =
        projection.paragraph(join.nextBlockId) ??
        panic("A resolved merge lost its second paragraph");
      return claim({
        type: "merge",
        block,
        next: next.start - 1,
        joinsNow: !tracked,
        setsProperties: operation.mergedParagraphProperties !== undefined,
      });
    }
    case "deleteBlock":
      return claim({
        type: "deleteBlock",
        block,
        end: endOfParagraphWithItsTextBoxes(doc, block),
        node: paragraph.node,
      });
    case "insertBeforeBlock":
    case "insertAfterBlock":
      return claim({
        type: "insertion",
        at: gapAt(operation.type === "insertAfterBlock" ? "after" : "before"),
      });
    case "insertTable":
    case "insertSignatureTable":
      return claim({
        type: "insertion",
        at: gapAt(operation.position ?? "after"),
      });
    case "deleteTable": {
      const target = row();
      return claim({
        type: "deleteTable",
        position: target.tablePosition,
        node: target.table,
      });
    }
    case "deleteTableRow": {
      const target = row();
      return claim({
        type: "deleteTableRow",
        deletion: target,
        row: target.table.child(target.rowIndex),
        table: target.table,
      });
    }
    case "deleteTableColumn": {
      const removed = tableOperations.find(
        (op) => op.type === DOCUMENT_OP_TYPES.DELETE_COLUMN,
      );
      return claim({
        type: "deleteTableColumn",
        deletion: {
          tablePosition: row().tablePosition,
          columnIndex:
            removed?.column ??
            panic("A resolved column deletion lost its column"),
        },
      });
    }
    case "insertTableColumn":
    case "insertTableRow":
    case "splitTableCell":
      return claim({
        type: "tableStructure",
        tablePosition: row().tablePosition,
      });
    case "mergeTableCells": {
      const merge = tableOperations.find(
        (op) => op.type === DOCUMENT_OP_TYPES.MERGE_CELLS,
      );
      return claim({
        type: "tableStructure",
        tablePosition: row().tablePosition,
        merge: merge ?? panic("A resolved cell merge lost its rectangle"),
      });
    }
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

/**
 * A refused resolution under `reason`, with the skip's detail, and the
 * ground the skip reports where the reason alone does not say why.
 */
type ResolutionRefusal = (
  reason: FolioAIEditSkipReason,
  message?: string,
  ground?: CanonicalRefusalGround,
) => Result<never, CanonicalPublicOperationResolutionError>;

/** A new public kind cannot bypass a canonical compiler/refusal decision. */
export const CANONICAL_PUBLIC_OPERATION_DISPOSITIONS: {
  readonly replaceInBlock: "compile";
  readonly replaceRange: "compile";
  readonly replaceBlock: "compile";
  readonly splitBlock: "compile";
  readonly formatRange: "compile";
  readonly mergeBlockWithNext: "compile";
  readonly setBlockParagraphProperties: "compile";
  readonly insertAfterBlock: "compile";
  readonly insertBeforeBlock: "compile";
  readonly deleteBlock: "compile";
  readonly commentOnBlock: "compile";
  readonly commentOnRange: "compile";
  readonly insertTable: "compile";
  readonly insertSignatureTable: "compile";
  readonly deleteTable: "compile";
  readonly insertTableRow: "compile";
  readonly deleteTableRow: "compile";
  readonly insertTableColumn: "compile";
  readonly deleteTableColumn: "compile";
  readonly mergeTableCells: "compile";
  readonly splitTableCell: "compile";
  readonly deleteNote: "compile";
} = {
  replaceInBlock: "compile",
  replaceRange: "compile",
  replaceBlock: "compile",
  splitBlock: "compile",
  formatRange: "compile",
  mergeBlockWithNext: "compile",
  setBlockParagraphProperties: "compile",
  insertAfterBlock: "compile",
  insertBeforeBlock: "compile",
  deleteBlock: "compile",
  commentOnBlock: "compile",
  commentOnRange: "compile",
  insertTable: "compile",
  insertSignatureTable: "compile",
  deleteTable: "compile",
  insertTableRow: "compile",
  deleteTableRow: "compile",
  insertTableColumn: "compile",
  deleteTableColumn: "compile",
  mergeTableCells: "compile",
  splitTableCell: "compile",
  deleteNote: "compile",
} as const satisfies Record<FolioDocumentOperation["type"], "compile">;

/**
 * A request the operation vocabulary does not take, or names a place the
 * document has no address for: refused as the request, not as a capability
 * the session lacks.
 */
const INVALID_REQUEST: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.invalidRequest,
};
/** A place the operation named that an earlier change of its batch moved on. */
const STALE: CanonicalRefusalGround = { condition: CANONICAL_CONDITION.stale };
/** A shape the session built itself and then could not read back: a defect. */
const INTERNAL: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.internal,
};

/**
 * The public reason a batch the session refused to stage reports: a no-op
 * for one that changes nothing, a content control's lock as the lock, a
 * document that moved on as a stale range, and any other refusal as a block
 * the session does not take, under the session's own ground.
 */
const stagingRefusalReason = (
  reason: "refused" | "noChange",
  ground: CanonicalRefusalGround,
): FolioAIEditSkipReason => {
  if (reason === "noChange") return "noopOperation";
  if (ground.rule === CANONICAL_RULE.contentControlLock)
    return "contentControlLock";
  if (ground.condition === CANONICAL_CONDITION.stale) return "staleRange";
  return "unsupportedBlock";
};

export type CanonicalPublicOperationOptions = Omit<
  ApplyFolioDocumentOperationsOptions,
  "view" | "createUndoHandle" | "createCommentId"
>;

type CommentOperation = {
  [
    Operation in FolioDocumentOperation as Operation["type"]
  ]: "comment" extends keyof Operation ? Operation : never;
}[FolioDocumentOperation["type"]];

type PreparedOperation = {
  intents: readonly EditorIntent[];
  normalizations: readonly FolioAIEditNormalization[];
  from: number;
  to: number;
  /** Deleted source spans of a tracked text replacement, in source order. */
  deletionSpans?: readonly { from: number; to: number }[];
  /** Range threads whose opening anchors this whole-block replacement owns. */
  retireCommentIds?: readonly number[];
  /**
   * A deletion of a paragraph that stands between two tables
   * (`standsBetweenTables`): it takes the words only, in every mode, and
   * nothing as it runs takes the paragraph whole.
   */
  keepsTablesApart?: true;
  /**
   * A deletion of a paragraph that ends a section before a table or a content
   * control and keeps its mark and break: the paragraph before it as it runs
   * joins into that mark (`sectionEndDeletionAsItRuns`).
   */
  keepsSectionBreak?: true;
} & (
  | { type: "plain"; operation: FolioDocumentOperation }
  | {
      type: "commented";
      operation: CommentOperation;
      comment: {
        text: string;
        from: TextPosition;
        to: TextPosition;
        /**
         * The comment covers the paragraphs the operation inserts, whose
         * identities the compiler gives: its range is read after compiling.
         */
        inserted?: true;
      };
    }
);

type ResolveCommentOptions = {
  operation: FolioDocumentOperation;
  from: TextPosition;
  to: TextPosition;
};

const resolveComment = ({ operation, from, to }: ResolveCommentOptions) => {
  if ("comment" in operation && operation.comment !== undefined) {
    return {
      type: "commented",
      operation,
      comment: { text: operation.comment.text, from, to },
    } as const satisfies Pick<
      Extract<PreparedOperation, { type: "commented" }>,
      "type" | "operation" | "comment"
    >;
  }
  return { type: "plain", operation } as const;
};

/**
 * The two paragraphs a direct operation's intents join, if one paragraph's
 * content ends up in another: a deletion that keeps the paragraph before it
 * leaves nothing of the deleted paragraph there, and joins nothing.
 */
const joinedParagraphsOf = (
  operation: FolioDocumentOperation,
  intents: readonly EditorIntent[],
): FolioAIEditParagraphIdentity | undefined => {
  const join = intents.find(
    (intent): intent is Extract<EditorIntent, { type: "joinParagraphs" }> =>
      intent.type === "joinParagraphs",
  );
  if (join === undefined) return undefined;
  if (operation.type === "deleteBlock" && join.survivor === "first")
    return undefined;
  // A deletion joins only when it takes a container's final paragraph, whose
  // id then holds the previous paragraph's words.
  const cause =
    operation.type === "deleteBlock"
      ? JOIN_CAUSES.FINAL_DELETION
      : JOIN_CAUSES.JOIN;
  return join.survivor === "first"
    ? joinedParagraphIdentity({
        cause,
        blockId: join.blockId,
        retiredBlockId: join.nextBlockId,
      })
    : joinedParagraphIdentity({
        cause,
        blockId: join.nextBlockId,
        retiredBlockId: join.blockId,
      });
};

/**
 * The join a tracked operation made at once: a paragraph mark it took was a
 * pending insertion of the same author, which goes without review. Where the
 * paragraph a deletion deletes keeps its id (`deletedKey`, as the paragraph
 * stood when the operation ran), that id holds the inserted paragraph's words.
 */
const trackedJoinOf = (
  deletedKey: string | undefined,
  absorbed: readonly ParagraphAbsorption[] | undefined,
): FolioAIEditParagraphIdentity | undefined => {
  const join = absorbed?.at(0);
  if (join === undefined) return undefined;
  return joinedParagraphIdentity({
    cause:
      idKey(join.survivor) === deletedKey
        ? JOIN_CAUSES.FINAL_DELETION
        : JOIN_CAUSES.JOIN,
    blockId: join.survivor,
    retiredBlockId: join.absorbed,
  });
};

const SPACING_FIELDS = [
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "lineSpacingRule",
  "beforeAutospacing",
  "afterAutospacing",
] as const satisfies readonly (keyof FolioAIParagraphSpacing)[];
const INDENTATION_FIELDS = [
  "indentLeft",
  "indentRight",
  "indentFirstLine",
  "hangingIndent",
] as const satisfies readonly (keyof FolioAIParagraphIndentation)[];

/**
 * The stated paragraph properties an operation writes: each given property
 * as it says, a spacing or indentation object as the whole direct child, so
 * an attribute it leaves out is removed, and `null` clears a property back
 * to what the style gives. The patch states the paragraph as the parser reads
 * the saved file back: the spacing sides the paragraph states are marked
 * explicit by the parser's own rule, and an indentation is held as read.
 */
const statedParagraphPatch = (
  properties: FolioAIBlockParagraphProperties,
): ParagraphPropsPatch => {
  const patch: Record<string, unknown> = {};
  if (properties.styleId !== undefined) {
    patch["styleId"] = properties.styleId;
    // The numbering the old style supplied is no longer the paragraph's:
    // list normalization derives it again from the style the patch sets.
    patch["numPrFromStyle"] = null;
  }
  if (properties.outlineLevel !== undefined)
    patch["outlineLevel"] = properties.outlineLevel;
  if (properties.alignment !== undefined)
    patch["alignment"] = properties.alignment;
  // Stated numbering as given; inheriting removes the stated value.
  const { numbering } = properties;
  if (numbering !== undefined && numbering.kind !== "newList")
    patch["numPr"] = numbering.kind === "inherit" ? null : numbering;
  const { spacing, indentation } = properties;
  if (spacing !== undefined) {
    for (const field of SPACING_FIELDS)
      patch[field] = spacing === null ? null : (spacing[field] ?? null);
    patch["spacingExplicit"] =
      spacing === null ? null : (spacingSidesAsRead(spacing) ?? null);
  }
  if (indentation !== undefined) {
    const read = indentation === null ? null : indentationAsRead(indentation);
    for (const field of INDENTATION_FIELDS)
      patch[field] = read === null ? null : (read[field] ?? null);
  }
  // Every key is a ParagraphFormatting field set to its value or null.
  return patch as ParagraphPropsPatch;
};

type ResolveParagraphPropertiesOptions = {
  mintList: ReturnType<typeof createBatchListMinter>;
  operation: Extract<
    FolioDocumentOperation,
    { type: "setBlockParagraphProperties" }
  >;
  paragraph: NonNullable<ReturnType<CanonicalProjection["paragraph"]>>;
  projection: CanonicalProjection;
  refusal: ResolutionRefusal;
};

const resolveParagraphProperties = ({
  operation,
  paragraph,
  projection,
  mintList,
  refusal,
}: ResolveParagraphPropertiesOptions) => {
  const requested = operation.properties.numbering;
  const stated = statedNumbering(requested, mintList);
  const patch = statedParagraphPatch({
    ...operation.properties,
    ...(stated.numbering === undefined ? {} : { numbering: stated.numbering }),
  });
  if (Object.keys(patch).length === 0) return refusal("emptyOperation");
  const at = projection.addressAt(paragraph.start);
  if (at.isErr())
    return refusal("unsupportedBlock", undefined, at.error.ground);
  const intents: EditorIntent[] = [
    {
      type: "formatParagraph",
      at: at.value,
      patch,
      ...(stated.newList === undefined ? {} : { newList: stated.newList }),
    },
  ];
  return Result.ok({
    type: "plain" as const,
    operation,
    intents,
    normalizations: [],
    from: paragraph.start,
    to: paragraph.start + paragraph.node.content.size,
  });
};

/**
 * The intent that states `properties` on one paragraph by its identity,
 * none when they state nothing.
 */
const statedPropertiesIntents = ({
  story,
  blockId,
  properties,
  mintList,
}: {
  story: OpStory;
  blockId: string;
  properties: FolioAIBlockParagraphProperties | undefined;
  mintList: ReturnType<typeof createBatchListMinter>;
}): EditorIntent[] => {
  if (properties === undefined) return [];
  const stated = statedNumbering(properties.numbering, mintList);
  const patch = statedParagraphPatch({
    ...properties,
    ...(stated.numbering === undefined ? {} : { numbering: stated.numbering }),
  });
  if (Object.keys(patch).length === 0) return [];
  return [
    {
      type: "formatParagraph",
      at: { story, blockId, offset: 0 },
      patch,
      ...(stated.newList === undefined ? {} : { newList: stated.newList }),
    },
  ];
};

type BlockInsertion = Extract<
  FolioDocumentOperation,
  { type: "insertAfterBlock" | "insertBeforeBlock" }
>;

const isBlockInsertion = (
  operation: FolioDocumentOperation,
): operation is BlockInsertion =>
  operation.type === "insertAfterBlock" ||
  operation.type === "insertBeforeBlock";

type TableInsertion = TableInsertionOperation;

type StaysInAnchorCellOptions = {
  operation: FolioDocumentOperation;
  doc: PMNode;
  /** The paragraph the insertion goes beside. */
  anchor: { start: number };
};

/**
 * Whether `operation` puts its paragraph in the table cell `anchor` sits in,
 * beside `anchor`: a paragraph insertion anchored in a cell does unless it
 * asks for `tablePlacement: "besideTable"`. A table insertion goes beside the
 * outermost table, and one anchored outside every table has no cell.
 */
const staysInAnchorCell = ({
  operation,
  doc,
  anchor,
}: StaysInAnchorCellOptions): boolean =>
  isBlockInsertion(operation) &&
  operation.tablePlacement !== "besideTable" &&
  findOutermostTableBoundary(doc, anchor.start - 1) !== null;

type ProjectedParagraph = NonNullable<
  ReturnType<CanonicalProjection["paragraph"]>
>;

/**
 * The start of the block list holding the paragraph `blockId` names, at
 * `position`: where a block goes before a first block that holds no
 * paragraph to name it by, such as an empty content control.
 */
type ListStartPlace = { blockId: string; position: number };

type ResolveBlockInsertionOptions = {
  mintList: ReturnType<typeof createBatchListMinter>;
  operation: BlockInsertion;
  /** Where the insertion goes in place of beside `paragraph`. */
  listStart?: ListStartPlace;
  /** The paragraph the insertion goes beside. */
  paragraph: ProjectedParagraph;
  /** The paragraph the operation names, which a pending join may move from. */
  named: ProjectedParagraph;
  /** The paragraph whose stated properties the new paragraph copies. */
  formattingSource: ProjectedParagraph;
  projection: CanonicalProjection;
  /** The document before the batch, which the projection shows. */
  document: Document;
  noteReferences: NoteReferenceLabels;
  story: OpStory;
  refusal: ResolutionRefusal;
  skipAlike: (
    reason: FolioAIEditSkipReason,
    message: string,
  ) => Result<never, CanonicalPublicOperationResolutionError>;
  /** The insertion stays in the anchor's table cell (`staysInAnchorCell`). */
  staysInCell: boolean;
};

/**
 * Where an insertion beside `paragraph` goes: beside the paragraph, in its
 * table cell when it sits in one (`staysInCell`), or beside the outermost
 * table holding that cell (`tablePlacement: "besideTable"`). There the point
 * names the paragraph on the far side of the table; where none stands there
 * (the table starts its container, or a table or control stands beside it),
 * it names the table itself.
 */
const blockInsertionPlace = (
  operation: BlockInsertion,
  paragraph: NonNullable<ReturnType<CanonicalProjection["paragraph"]>>,
  projection: CanonicalProjection,
  noteReferences: NoteReferenceLabels,
  staysInCell: boolean,
): { at: TableInsertionPoint; position: number } | undefined => {
  const side = operation.type === "insertAfterBlock" ? "after" : "before";
  // An insertion that joins the anchor's cell stands beside the anchor, as
  // one in the body does.
  const table = staysInCell
    ? null
    : findOutermostTableBoundary(projection.doc, paragraph.start - 1);
  // Put before a paragraph or a table, a block lands before the blocks right
  // before it that accepting removes whole, at the start of its gap, as the
  // legacy engine puts it: accepted, both sides of those blocks are one
  // place, and a block put after one of them follows this one there.
  const atGapStart = (boundary: number, position: number) => {
    const gap = insertionGap(projection.doc, boundary, "before");
    if (gap >= boundary) return undefined;
    const $gap = projection.doc.resolve(gap);
    const first = $gap.nodeAfter;
    const end = paragraphBeside($gap, "before", projection);
    if (end !== undefined)
      return { at: { type: "after", blockId: end.blockId } as const, position };
    // Without a preceding paragraph, the pending-deleted table itself
    // supplies the address at the start of the gap.
    if (first?.type.name === "table") {
      const blockId = tableBlockAddress(projection, {
        table: first,
        tableStart: gap + 1,
      });
      if (blockId !== undefined)
        return { at: { type: "beforeTable", blockId } as const, position };
    }
    const start =
      first?.type.name === "paragraph"
        ? projection.paragraphStartingAt(gap)
        : undefined;
    return start === undefined
      ? undefined
      : { at: { type: "before", blockId: start.blockId } as const, position };
  };
  if (table === null && side === "before") {
    const place = atGapStart(paragraph.start - 1, paragraph.start);
    // One that joins its anchor's cell is named by the anchor itself, never
    // by a pending-deleted table before it, which the outermost table's side
    // would stand in for.
    if (
      place !== undefined &&
      !(staysInCell && place.at.type === "beforeTable")
    )
      return place;
  }
  if (table === null)
    return {
      at: { type: side, blockId: paragraph.blockId },
      position:
        side === "after"
          ? paragraph.start + paragraph.node.content.size
          : paragraph.start,
    };
  // Before a table a pending join runs words into, the block goes before
  // the join, which accepting makes one paragraph with the first cell.
  const joining =
    side === "before"
      ? firstParagraphJoiningTable({
          doc: projection.doc,
          paragraphPos: table.before,
          noteReferences,
        })
      : null;
  const joined =
    joining === null ? undefined : projection.paragraphStartingAt(joining);
  if (joined !== undefined)
    return {
      at: { type: "before", blockId: joined.blockId },
      position: joined.start,
    };
  const position = table[side];
  const walked = side === "before" ? atGapStart(position, position) : undefined;
  if (walked !== undefined) return walked;
  const $beside = projection.doc.resolve(position);
  const neighbour = paragraphBeside(
    side === "before" ? beforeCommentStarts($beside) : $beside,
    side,
    projection,
  );
  // After the table is before the paragraph that follows it, and before it
  // is after the one it follows.
  if (neighbour !== undefined)
    return {
      at: {
        type: side === "after" ? "before" : "after",
        blockId: neighbour.blockId,
      },
      position,
    };
  const outerTable = projection.doc.nodeAt(table.before);
  const blockId =
    outerTable === null
      ? undefined
      : tableBlockAddress(projection, {
          table: outerTable,
          tableStart: table.before + 1,
        });
  if (blockId === undefined) return undefined;
  return {
    at: { type: side === "after" ? "afterTable" : "beforeTable", blockId },
    position,
  };
};

/**
 * A gap before a table without the comment starts standing right before the
 * table: the comments they open cover the table, and no block put before it.
 */
const beforeCommentStarts = ($gap: ResolvedPos): ResolvedPos => {
  let position = $gap.pos;
  for (let index = $gap.index() - 1; index >= 0; index -= 1) {
    const node = $gap.parent.child(index);
    if (
      !isCommentRangeBoundaryNode(node) ||
      readCommentRangeBoundaryMarker(node.attrs["marker"])?.type !==
        "commentRangeStart"
    )
      break;
    position -= node.nodeSize;
  }
  return position === $gap.pos ? $gap : $gap.doc.resolve(position);
};

/** The block on `side` of a gap: before it, past the text boxes drawn in it. */
const blockBeside = (
  $gap: ResolvedPos,
  side: "before" | "after",
): { node: PMNode; position: number } | null => {
  if (side === "before") return blockWithItsTextBoxesBefore($gap);
  const node = $gap.nodeAfter;
  return node === null ? null : { node, position: $gap.pos };
};

/** The paragraph `blockBeside` finds, if it is one. */
const paragraphBeside = (
  $gap: ResolvedPos,
  side: "before" | "after",
  projection: CanonicalProjection,
): ProjectedParagraph | undefined => {
  const beside = blockBeside($gap, side);
  return beside?.node.type.name === "paragraph"
    ? projection.paragraphStartingAt(beside.position)
    : undefined;
};

/** Where an insertion beside a paragraph goes, and whose properties it copies. */
type BesidePendingJoin = {
  place: ProjectedParagraph;
  formattingSource: ProjectedParagraph;
};

/** Beside the paragraph an insertion names as it stands, with its properties. */
const besideAsItStands = (
  paragraph: ProjectedParagraph,
): BesidePendingJoin => ({
  place: paragraph,
  formattingSource: paragraph,
});

/**
 * Where a block put after `paragraph` goes: past the text boxes drawn in it,
 * which the editor holds as blocks after it and the package as its content.
 */
const positionAfter = (paragraph: ProjectedParagraph, doc: PMNode): number =>
  endOfParagraphWithItsTextBoxes(doc, paragraph.start - 1);

type PlaceAfterOptions = Omit<BesidePendingJoinOptions, "side">;

type TakesBlockAfterOptions = {
  words: ProjectedParagraph;
  /** The paragraph their break runs into, which keeps none. */
  survivor: number;
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
};

/**
 * Whether a block put after `words` takes over the break they lose: where the
 * paragraph it runs into holds a pending property change that lets it
 * (`receiverTakesBlock`). Without such a change the block goes after that
 * paragraph and takes its mark, so rejecting the block alone leaves the
 * deletion as it was. Where the join runs on into a table, it cannot.
 */
const takesBlockAfter = ({
  words,
  survivor,
  projection,
  noteReferences,
}: TakesBlockAfterOptions): boolean => {
  const { doc } = projection;
  const final =
    projection.paragraphStartingAt(survivor) ??
    panic("A pending join lost its paragraph.");
  return (
    (final.source.propertyChanges?.length ?? 0) > 0 &&
    receiverTakesBlock(final.source, words.source) &&
    !joinStopsAtTableAfter({
      insertedBlock: "paragraph",
      doc,
      paragraphPos: positionAfter(final, doc),
      noteReferences,
    })
  );
};

/**
 * Where a paragraph put after `paragraph` goes (`insertionAfterPendingBreak`):
 * right after it, or after the paragraph its pending join leaves with words, in every
 * mode, so a suggestion lands where the same tracked insertion does.
 */
const placeAfter = ({
  paragraph,
  projection,
  noteReferences,
}: PlaceAfterOptions): BesidePendingJoin => {
  const rule = insertionAfterPendingBreak({
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
  });
  switch (rule.type) {
    case "afterParagraph":
      return besideAsItStands(paragraph);
    case "afterJoin": {
      // The block takes over the break the words lose (`pastWordlessJoin`).
      if (
        rule.keepsWords &&
        takesBlockAfter({
          words: paragraph,
          survivor: rule.survivor,
          projection,
          noteReferences,
        })
      )
        return besideAsItStands(paragraph);
      const end =
        projection.paragraphStartingAt(rule.survivor) ??
        panic("A pending join lost its paragraph.");
      return besideAsItStands(end);
    }
    default: {
      const unreachable: never = rule;
      return unreachable;
    }
  }
};

type BesidePendingJoinOptions = {
  side: "before" | "after";
  paragraph: ProjectedParagraph;
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
};

/** `formatting` with no numbering of its own or from its style. */
const withoutNumbering = ({
  numPr: _numPr,
  numPrFromStyle: _numPrFromStyle,
  ...formatting
}: ParagraphFormatting): ParagraphFormatting => formatting;

/**
 * Whether accepting every pending change takes the paragraph whole: its break
 * goes (deleted, or inserted and deleted since), and every record it holds is
 * deleted or moved away.
 */
const isTakenWholeOnAcceptance = ({ pPrMark, content }: Paragraph) =>
  (pPrMark?.kind === "del" ||
    pPrMark?.kind === "moveFrom" ||
    pPrMark?.deletion !== undefined) &&
  content.every(({ type }) => type === "deletion" || type === "moveFrom");

type LentFormattingOptions = {
  formatting: ParagraphFormatting | undefined;
  source: Paragraph;
  /** The operation names `source` itself, not a paragraph a join reaches. */
  namesSource: boolean;
};

type LentProperties = {
  formatting: ParagraphFormatting | undefined;
  /** What every word of the source paragraph states about its type. */
  run: TextFormatting | undefined;
};

/**
 * The run properties an inserted paragraph's words take from the paragraph it
 * copies: the typeface, its size and colour, and the language. Emphasis is
 * the inserted text's own to state.
 */
const LENT_RUN_PROPERTIES = [
  "fontFamily",
  "fontSize",
  "fontSizeCs",
  "color",
  "language",
] as const satisfies readonly (keyof TextFormatting)[];

/**
 * The type `source` sets its words in, where all of them state the same: a
 * document that formats its runs and not its styles reads on in one type.
 *
 * Its words are the text the accepted view shows, so a tracked insertion,
 * accepted, reads as the direct one: what a pending deletion or move takes
 * away, at any depth, is not among them. Nor is what a field shows, its cached
 * result included: that carries the field's own formatting (a link's colour),
 * and the inserted paragraph is plain text, not a field. Nor is hidden text
 * (`w:vanish`, stated on the run as folio's text readers read it), or the
 * prompt a content control shows in place of content, set in the prompt's
 * own type: inline, or around the paragraph's block, so a paragraph inside a
 * control showing its placeholder lends nothing.
 */
const lentRunFormatting = (
  source: Parameters<typeof paragraphVisibleTextRuns>[0],
): TextFormatting | undefined => {
  const words = paragraphVisibleTextRuns(source)
    .filter(
      ({ run, text, kind }) =>
        kind === "content" &&
        run.formatting?.hidden !== true &&
        text.trim() !== "",
    )
    .map(({ run }) => run);
  const [first, ...rest] = words;
  if (first?.formatting === undefined) return undefined;
  const lent: TextFormatting = {};
  for (const property of LENT_RUN_PROPERTIES) {
    const value = first.formatting[property];
    if (
      value !== undefined &&
      rest.every(
        ({ formatting }) =>
          canonicalJson(formatting?.[property]) === canonicalJson(value),
      )
    )
      Object.assign(lent, { [property]: value });
  }
  return Object.keys(lent).length === 0 ? undefined : lent;
};

/**
 * The properties an inserted paragraph copies from `source`. A paragraph a
 * pending join reaches, which a pending deletion takes whole, lends no
 * numbering: once accepted, the list item it was is gone. A paragraph the
 * operation names lends all of them, as the default engine copies them.
 */
const lentFormatting = ({
  formatting,
  source,
  namesSource,
}: LentFormattingOptions): ParagraphFormatting | undefined =>
  formatting !== undefined && !namesSource && isTakenWholeOnAcceptance(source)
    ? withoutNumbering(formatting)
    : formatting;

/**
 * The ids of the paragraphs right before the one at `paragraphPos` that a
 * pending deletion already takes whole, nearest first: accepted, the block
 * before them borders it.
 */
const goneWholeBefore = (doc: PMNode, paragraphPos: number): string[] => {
  const at = doc.resolve(paragraphPos);
  const ids: string[] = [];
  for (let index = at.index() - 1; index >= 0; index--) {
    const previous = at.parent.child(index);
    if (anchoredTextBoxId(previous) !== undefined) continue;
    const id: unknown = previous.attrs["paraId"];
    if (
      previous.type.name !== "paragraph" ||
      !goesWholeOnAcceptance(previous) ||
      typeof id !== "string"
    )
      break;
    ids.push(id);
  }
  return ids;
};

/**
 * Whether a pending deletion already takes `paragraph` whole, mark and words:
 * a deleted mark, or an added one deleted since (`markGoesWhenAccepted`).
 */
const goesWholeOnAcceptance = (paragraph: PMNode): boolean =>
  paragraph.type.name === "paragraph" &&
  markGoesWhenAccepted(paragraph.attrs["pPrMark"]) &&
  !paragraphContentOf(paragraph, "accepted");

/** Whether `paragraph` goes whole and a content control follows it. */
const goesWholeBeforeControl = (
  paragraph: ProjectedParagraph,
  projection: CanonicalProjection,
): boolean =>
  goesWholeOnAcceptance(paragraph.node) &&
  projection.doc.nodeAt(positionAfter(paragraph, projection.doc))?.type.name ===
    "blockSdt";

/**
 * Where an insertion beside `paragraph` goes, read as the joined paragraph a
 * pending join makes of it in the document the batch read
 * (`pendingJoinParagraphs`, which the legacy engine places by too): after
 * the join's last paragraph, or before its first, copying the properties of
 * the paragraph the join leaves, which the joined paragraph has. The batch's
 * other operations do not move it: a split of the paragraph the join leaves
 * puts the block after both halves, as one put after that paragraph goes.
 * Where no join reads the paragraph, `pendingJoinParagraphs` names the
 * paragraph itself on that side, so the block goes beside it: one place
 * decides, so a paragraph going whole that earlier words run into is placed
 * before those words, as every other paragraph of the join is.
 */
const besidePendingJoin = ({
  side,
  paragraph,
  projection,
  noteReferences,
}: BesidePendingJoinOptions): BesidePendingJoin => {
  const options = {
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
  };
  const join = pendingJoinParagraphs(options);
  const at = (position: number) =>
    position === options.paragraphPos
      ? paragraph
      : projection.paragraphStartingAt(position);
  const end = at(join.last);
  const place = side === "after" ? end : at(join.first);
  if (place === undefined || end === undefined)
    return panic("A pending join lost its paragraph.");
  return { place, formattingSource: end };
};

/**
 * The paragraph a block put beside `paragraph` goes after, where words run
 * through it into a mark that keeps none (`wordsJoinedIntoNone`).
 */
const pastWordlessJoin = ({
  paragraph,
  projection,
  noteReferences,
  side,
}: BesidePendingJoinOptions): ProjectedParagraph | undefined => {
  const join = wordsJoinedIntoNone({
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
  });
  if (join === null) return undefined;
  const words =
    projection.paragraphStartingAt(join.words) ??
    panic("A pending join lost its paragraph.");
  // After the join's end, a block takes the mark kept there, unless it can
  // take over the break the words lose: then it goes after them.
  return side === "before" ||
    takesBlockAfter({
      words,
      survivor: join.survivor,
      projection,
      noteReferences,
    })
    ? words
    : undefined;
};

/**
 * Whose properties a block put beside `named` copies where it goes after
 * `place` (`pastWordlessJoin`): `named` as it stands, which holds the
 * properties of the words joined into it. A block put there earlier gave it
 * its own, so past pending insertions it is the paragraph before them.
 */
const lenderPastInsertions = (
  place: ProjectedParagraph,
  named: ProjectedParagraph,
  projection: CanonicalProjection,
): ProjectedParagraph => {
  if (!holdsOnlyInsertedContent(place.node)) return named;
  for (
    let before = blockWithItsTextBoxesBefore(
      projection.doc.resolve(place.start - 1),
    );
    before?.node.type.name === "paragraph";
    before = blockWithItsTextBoxesBefore(
      projection.doc.resolve(before.position),
    )
  )
    if (!holdsOnlyInsertedContent(before.node))
      return projection.paragraphStartingAt(before.position) ?? named;
  return named;
};

/**
 * One new paragraph beside the anchor, as the legacy engine writes it: the
 * anchor's stated paragraph properties unless `inheritFormatting` is false,
 * with the operation's own on top, holding the text as one run in the type of
 * the anchor's words ({@link lentRunFormatting}) unless the operation names a
 * style. Markdown runs take that type too, beneath their own emphasis.
 */
const resolveBlockInsertion = ({
  operation,
  listStart,
  paragraph,
  named,
  formattingSource,
  projection,
  document,
  noteReferences,
  story,
  mintList,
  refusal,
  skipAlike,
  staysInCell,
}: ResolveBlockInsertionOptions) => {
  const { text } = operation;
  const markdown =
    operation.textFormat === "markdown"
      ? compileMarkdownInsertion(text)
      : undefined;
  if (markdown?.type === "unsupported")
    return skipAlike("unsupportedBlock", markdown.message);
  const requested =
    markdown?.listKind === undefined
      ? operation.numbering
      : ({ kind: "newList", format: markdown.listKind } as const);
  const stated = statedNumbering(requested, mintList);
  const inline = operation.lineBreakMode === "inline";
  // A comparison writes the references its paragraph brings as their
  // markers, which it turns back into references once the batch lands. Any
  // other insertion has no note to give a marker it writes: the operations
  // create no notes, so the marker would read as a reference the document
  // does not hold.
  if (
    markdown === undefined &&
    !noteReferenceEditsAllowed() &&
    /\[\^(?:e)?\d+\]/u.test(text)
  )
    return refusal(
      "protectedReference",
      "An insertion writes no note marker of its own.",
    );
  // Each line its own paragraph, blank lines dropped, as the legacy engine
  // splits them; inline, line breaks stay in the one paragraph. A tab is a
  // tab element either way.
  const split =
    markdown === undefined && !inline && LINE_BREAK_PATTERN.test(text);
  const lines = split
    ? text.split(LINE_BREAK_PATTERN).filter((line) => line.trim().length > 0)
    : [text];
  const texts = lines.length === 0 ? [""] : lines;
  const ownPatch = Object.entries(
    statedParagraphPatch({
      ...(operation.styleId === undefined
        ? {}
        : { styleId: operation.styleId }),
      ...(operation.outlineLevel === undefined
        ? {}
        : { outlineLevel: operation.outlineLevel }),
      ...(operation.alignment === undefined
        ? {}
        : { alignment: operation.alignment }),
      ...(operation.spacing === undefined
        ? {}
        : { spacing: operation.spacing }),
      ...(operation.indentation === undefined
        ? {}
        : { indentation: operation.indentation }),
      ...(stated.numbering === undefined
        ? {}
        : { numbering: stated.numbering }),
    }),
  );
  // A Markdown list formats every item alike, the scope the legacy engine
  // gives it; Markdown states no scope of its own.
  const everyParagraph =
    operation.formattingScope === "allParagraphs" ||
    markdown?.listKind !== undefined;
  // The first paragraph takes the operation's formatting; later ones are
  // body paragraphs unless the scope formats every paragraph alike.
  const formats = (index: number) => index === 0 || everyParagraph;
  const markdownNumbering =
    stated.numbering?.kind === "reference" ? stated.numbering : undefined;
  let markdownParagraphs:
    Omit<MarkdownParagraph, "listRendering">[] | undefined;
  if (markdown !== undefined) {
    markdownParagraphs = [];
    for (const {
      listRendering: _listRendering,
      ...item
    } of markdown.paragraphs) {
      if (markdownNumbering !== undefined)
        item.formatting = { ...item.formatting, numPr: markdownNumbering };
      markdownParagraphs.push(item);
    }
  }
  // The source's properties with the operation's set or cleared over them.
  const paragraphsFrom = ({
    formatting: source,
    run,
  }: LentProperties): Paragraph[] => {
    const lentRun =
      operation.inheritFormatting === false || operation.styleId !== undefined
        ? undefined
        : run;
    if (markdownParagraphs !== undefined)
      return markdownParagraphs.map((written, index) =>
        Object.assign({}, written, {
          content: written.content.map((markdownRun) =>
            inType(formats(index) ? lentRun : undefined, markdownRun),
          ),
        }),
      );
    const formatting: Record<string, unknown> =
      operation.inheritFormatting === false ? {} : { ...source };
    for (const [key, value] of ownPatch)
      if (value === null) Reflect.deleteProperty(formatting, key);
      else formatting[key] = value;
    return texts.map((line, index): Paragraph => {
      const own: Record<string, unknown> = formats(index)
        ? { ...formatting }
        : {};
      if (index === 0 && operation.pageBreakBefore === true)
        own["pageBreakBefore"] = true;
      // An authored page break stands in for the first paragraph's text.
      const pageBreak = index === 0 ? operation.hardPageBreak : undefined;
      let content: Paragraph["content"] = [];
      if (pageBreak !== undefined)
        content = [
          {
            type: "run",
            content: [
              {
                type: "break",
                breakType: "page",
                ...(pageBreak.clear === undefined
                  ? {}
                  : { clear: pageBreak.clear }),
              },
            ],
          },
        ];
      else if (line !== "")
        content = emphasisRuns(line, formats(index) ? lentRun : undefined);
      return {
        type: "paragraph",
        content,
        // The anchor's properties with the operation's set or cleared over them.
        ...(Object.keys(own).length === 0
          ? {}
          : { formatting: own as ParagraphFormatting }),
      };
    });
  };
  const sourceFormatting = paragraphFormattingWithAuthoredIndentation(
    formattingSource.source,
  );
  const namesSource = formattingSource.blockId === named.blockId;
  const paragraphs = paragraphsFrom({
    formatting: lentFormatting({
      formatting: sourceFormatting,
      source: formattingSource.source,
      namesSource,
    }),
    run: lentRunFormatting({
      paragraph: formattingSource.source,
      controls: (
        locateParagraphThroughTextBoxes(
          document,
          story,
          formattingSource.blockId,
        ) ?? panic("A projected paragraph is in the document.")
      ).controls,
    }),
  });
  const place =
    listStart === undefined
      ? blockInsertionPlace(
          operation,
          paragraph,
          projection,
          noteReferences,
          staysInCell,
        )
      : {
          at: { type: "containerStart", blockId: listStart.blockId } as const,
          position: listStart.position,
        };
  if (place === undefined)
    return refusal(
      "unsupportedBlock",
      "A table-side insertion needs a paragraph there.",
      INVALID_REQUEST,
    );
  // The anchor keeps its identity; the new paragraph takes a fresh one.
  const intents: EditorIntent[] = [
    {
      type: "insertParagraphs",
      story,
      at: place.at,
      paragraphs,
      ...(stated.newList === undefined ? {} : { newList: stated.newList }),
    },
  ];
  const { position } = place;
  // A comment covers the inserted text, so an insertion with no text has
  // nothing for it to cover, as the legacy engine finds.
  if (
    operation.comment !== undefined &&
    texts.every((line) => line.length === 0)
  )
    return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
  const normalizations: FolioAIEditNormalization[] = split
    ? [
        {
          id: operation.id,
          code: "splitMultilineText",
          paragraphCount: texts.length,
        },
      ]
    : [];
  const resolved = {
    intents,
    normalizations,
    from: position,
    to: position,
  };
  if (operation.comment === undefined)
    return Result.ok({ type: "plain" as const, operation, ...resolved });
  // Where the inserted paragraphs are is known once they are compiled; the
  // place they go in, at the edge of the paragraph they go beside, is the
  // point a comment marks where they hold no paragraph a range can name.
  const anchor = { story, blockId: place.at.blockId, offset: 0 };
  const beside =
    place.at.type === "after"
      ? projection.paragraph(place.at.blockId)
      : undefined;
  return Result.ok({
    type: "commented" as const,
    operation,
    comment: {
      text: operation.comment.text,
      from: anchor,
      to:
        beside === undefined
          ? anchor
          : { ...anchor, offset: paragraphLength(beside.source) },
      inserted: true as const,
    },
    ...resolved,
  });
};

/** Where a paragraph stands in `document`, and the edit clearing its words. */
const paragraphClearedAsItRuns = (
  document: Document,
  story: OpStory,
  blockId: string,
) => {
  // A text box's paragraphs are named through the story drawing it.
  const here = locateParagraphThroughTextBoxes(document, story, blockId);
  if (here === undefined) return undefined;
  const length = paragraphLength(here.paragraph);
  const cleared: EditorIntent[] =
    length === 0
      ? []
      : [
          {
            type: "replaceText",
            from: { story, blockId, offset: 0 },
            to: { story, blockId, offset: length },
            text: "",
          },
        ];
  return { here, cleared };
};

type SectionEndDeletionAsItRunsOptions = {
  document: Document;
  story: OpStory;
  blockId: string;
  tracked: boolean;
};

/**
 * A deletion of a paragraph that ends a section right before a table or a
 * content control (`keepsSectionBreak`), as it runs: the paragraph that then
 * stands before it, past range boundaries and paragraphs a pending deletion
 * takes whole, runs into its mark, which keeps the break. After another
 * block, no paragraph can take that mark over: it only loses its words. After
 * a paragraph ending a section of its own, or with none before it, it goes
 * whole.
 */
const sectionEndDeletionAsItRuns = ({
  document,
  story,
  blockId,
  tracked,
}: SectionEndDeletionAsItRunsOptions): readonly EditorIntent[] => {
  const whole: EditorIntent[] = [
    { type: "deleteParagraphs", story, blockIds: [blockId] },
  ];
  const located = paragraphClearedAsItRuns(document, story, blockId);
  if (located === undefined) return whole;
  const { here, cleared } = located;
  const before = here.blocks
    .slice(0, here.index)
    .findLast(
      (block) =>
        !isBlockBoundary(block) &&
        !(
          tracked &&
          block.type === "paragraph" &&
          markGoesWhenAccepted(block.pPrMark) &&
          !paragraphHoldsContentOnceAccepted(block)
        ),
    );
  if (before === undefined) return whole;
  if (before.type !== "paragraph") return cleared;
  if (before.paraId === undefined || before.sectionProperties !== undefined)
    return whole;
  if (!tracked)
    return [
      ...cleared,
      {
        type: "joinParagraphs",
        story,
        blockId: before.paraId,
        nextBlockId: blockId,
        survivor: directJoinSurvivor({ laterMarkRemains: true }),
      },
    ];
  return [
    {
      type: "replaceText",
      from: { story, blockId: before.paraId, offset: paragraphLength(before) },
      to: { story, blockId, offset: paragraphLength(here.paragraph) },
      text: "",
    },
  ];
};

type AddedMarkBeforeTableOptions = {
  document: Document;
  story: OpStory;
  blockId: string;
  author: string;
  intents: readonly EditorIntent[];
};

/**
 * Whether `paragraph` holds words of the original: text no pending insertion
 * or deletion marks. A tracked block deletion of a paragraph whose break is a
 * pending addition takes only such words before a table, and takes a
 * paragraph without them whole.
 */
const holdsOriginalWords = (paragraph: PMNode): boolean => {
  let holds = false;
  paragraph.descendants((node) => {
    if (
      node.isText &&
      !node.marks.some(
        ({ type }) => type.name === "insertion" || type.name === "deletion",
      )
    )
      holds = true;
    return !holds;
  });
  return holds;
};

/**
 * Whether a tracked deletion of `paragraph` (whose break is a pending
 * addition) records a deletion beside that addition before `following`.
 */
const addedMarkDeletedBeforeTable = (
  paragraph: BlockContent | undefined,
  following: BlockContent | undefined,
  author: string,
): paragraph is Paragraph & { paraId: string } =>
  paragraph?.type === "paragraph" &&
  paragraph.paraId !== undefined &&
  (paragraph.pPrMark?.kind === "ins" || paragraph.pPrMark?.kind === "moveTo") &&
  paragraph.pPrMark.deletion === undefined &&
  following?.type === "table" &&
  following.rows.length > 0 &&
  (paragraph.pPrMark.info.author !== author ||
    following.rows.some(
      (row) => row.structuralChange?.type === "tableRowInsertion",
    ));

const addedMarkBeforeTableAsItRuns = ({
  document,
  story,
  blockId,
  author,
  intents,
}: AddedMarkBeforeTableOptions): readonly EditorIntent[] => {
  const here = locateParagraphThroughTextBoxes(document, story, blockId);
  const blocks = here?.blocks ?? [];
  const index = here?.index ?? -1;
  const paragraph = blocks[index];
  const following = blocks[index + 1];
  const [only] = intents;
  if (
    following?.type === "paragraph" &&
    paragraph?.type === "paragraph" &&
    paragraph.paraId !== undefined &&
    paragraph.pPrMark?.kind === "ins" &&
    paragraph.pPrMark.deletion === undefined &&
    intents.length === 1 &&
    only?.type === "replaceText" &&
    idKey(only.from.blockId) === idKey(blockId) &&
    idKey(only.to.blockId) === idKey(blockId)
  )
    return [{ type: "deleteParagraphs", story, blockIds: [paragraph.paraId] }];
  // A paragraph before it whose mark goes runs into the table once both are
  // accepted, as it does when this one is deleted directly.
  if (!addedMarkDeletedBeforeTable(paragraph, following, author))
    return intents;
  return [{ type: "deleteParagraphs", story, blockIds: [paragraph.paraId] }];
};

type TakenOverBreakRetractionOptions = {
  document: Document;
  story: OpStory;
  blockId: string;
  author: string;
  suggestionId: string | undefined;
  intents: readonly EditorIntent[];
};

/**
 * A tracked deletion of the body's last paragraph, as the batch stands when
 * it runs, that takes back this owner's (`author`, and `suggestionId` in a
 * suggestion) insertion after the paragraph before it: that paragraph holds
 * the insertion's new break (`survivor: "first"`) and the last one only its
 * words, and the anchors of comments on them, under the former mark it took
 * over. The block deletion rejects that insertion, so the paragraph before
 * keeps its identity and gets its mark and properties back, and the comments
 * it leaves nothing of retire; a text range over the break would retire its
 * identity.
 */
const takenOverBreakRetractionAsItRuns = ({
  document,
  story,
  blockId,
  author,
  suggestionId,
  intents,
}: TakenOverBreakRetractionOptions): readonly EditorIntent[] => {
  const blocks = findStoryBody(document, story)?.content ?? [];
  const paragraph = blocks.at(-1);
  const previous = blocks.at(-2);
  const owns = (info: {
    author?: string | undefined;
    suggestionId?: string | undefined;
  }) => info.author === author && info.suggestionId === suggestionId;
  if (
    paragraph?.type !== "paragraph" ||
    paragraph.paraId === undefined ||
    idKey(paragraph.paraId) !== idKey(blockId) ||
    !paragraph.content.every(
      (item) =>
        (item.type === "insertion" && owns(item.info)) ||
        isCommentAnchorCarrierType(item.type),
    ) ||
    previous?.type !== "paragraph" ||
    previous.pPrMark?.kind !== "ins" ||
    previous.pPrMark.deletion !== undefined ||
    previous.pPrMark.survivor !== "first" ||
    !owns(previous.pPrMark.info)
  )
    return intents;
  return [{ type: "deleteParagraphs", story, blockIds: [paragraph.paraId] }];
};

/** The suggestion a suggested operation's records belong to: its own id, or the one it names. */
const suggestionIdOf = (
  mode: FolioDocumentOperationBatch["mode"],
  operation: FolioDocumentOperation,
): string | undefined =>
  mode === "suggested"
    ? (("suggestionId" in operation ? operation.suggestionId : undefined) ??
      operation.id)
    : undefined;

/**
 * The comment threads `before` holds that `after` no longer does: a tracked
 * operation that takes back its own insertion retires the comments it leaves
 * nothing of outright, as a direct deletion does.
 */
const commentsRetiredBetween = (
  before: Document,
  after: Document,
): number[] => {
  const kept = new Set(
    (after.package.document.comments ?? []).map(({ id }) => id),
  );
  return (before.package.document.comments ?? []).flatMap(({ id, parentId }) =>
    parentId === undefined && !kept.has(id) ? [id] : [],
  );
};

/**
 * Range threads whose source range starts in one paragraph and whose
 * reference mark it holds, with the block's whole range
 * (`blockCommentRetirement`): the only comments a whole-block replacement
 * names for retirement, and the range that takes their marks.
 */
const rangeCommentsAnchoredInBlock = (
  document: Document,
  doc: PMNode,
  story: OpStory,
  blockId: string,
) => {
  const retirement = blockCommentRetirement(document, story, blockId);
  // Coverage elsewhere projects the whole editor document: skip it when no
  // range starts here.
  if (retirement === undefined) return undefined;
  const coveredElsewhere = rangeCommentIdsCoveredOutsideBlock(doc, blockId);
  const commentIds = retirement.commentIds.filter(
    (id) => !coveredElsewhere.has(id),
  );
  return commentIds.length === 0
    ? undefined
    : { commentIds, from: retirement.from, to: retirement.to };
};

/** The node after `$pos` past any block-level range boundaries, if any. */
const nodePastBoundaries = ($pos: ResolvedPos): PMNode | null => {
  for (let index = $pos.index(); index < $pos.parent.childCount; index += 1) {
    const node = $pos.parent.child(index);
    if (!standsBesideBlocks(node)) return node;
  }
  return null;
};

/** The node before `$pos` past any block-level range boundaries, if any. */
const nodeBeforeBoundaries = ($pos: ResolvedPos): PMNode | null => {
  for (let index = $pos.index() - 1; index >= 0; index -= 1) {
    const node = $pos.parent.child(index);
    if (!standsBesideBlocks(node)) return node;
  }
  return null;
};

/** `nodeBeforeBoundaries`, past paragraphs that go whole once accepted. */
const nodeBeforePendingDeletions = ($pos: ResolvedPos): PMNode | null => {
  for (let index = $pos.index() - 1; index >= 0; index -= 1) {
    const node = $pos.parent.child(index);
    if (standsBesideBlocks(node)) continue;
    if (node.type.name === "paragraph" && goesWholeOnAcceptance(node)) continue;
    return node;
  }
  return null;
};

/** Whether every row of `table` is pending deletion. */
const pendingDeletionWhole = (table: PMNode): boolean => {
  let rows = 0;
  let deleted = 0;
  table.forEach((row) => {
    rows += 1;
    if (row.attrs["trDel"] != null) deleted += 1;
  });
  return rows > 0 && deleted === rows;
};

/**
 * The paragraph before tables pending deletion whole, every row of them, that
 * stand right before `$pos` past range boundaries: accepting those deletions
 * leaves it right before, so a tracked deletion of the container's last
 * paragraph there joins it, once they are accepted too. `null` when no such
 * table stands there.
 */
const paragraphPastPendingTables = ($pos: ResolvedPos): PMNode | null => {
  let passed = false;
  for (let index = $pos.index() - 1; index >= 0; index -= 1) {
    const node = $pos.parent.child(index);
    if (standsBesideBlocks(node)) continue;
    if (node.type.name !== "table") {
      return passed && node.type.name === "paragraph" ? node : null;
    }
    if (!pendingDeletionWhole(node)) return null;
    passed = true;
  }
  return null;
};

type StandsBetweenTablesOptions = {
  doc: PMNode;
  /** The boundary the walk back starts at. */
  before: number;
  /** The boundary the walk on starts at. */
  after: number;
  /** Whether a pending deletion takes a table whole. */
  goes: (block: PMNode) => boolean;
};

/**
 * Whether a table stands on both sides of a paragraph, reading past range
 * boundaries and the blocks accepting takes whole: neither divides the tables
 * once accepted.
 */
const standsBetweenTables = ({
  doc,
  before,
  after,
  goes,
}: StandsBetweenTablesOptions): boolean => {
  const passes = (block: PMNode) =>
    standsBesideBlocks(block) ||
    goes(block) ||
    (block.type.name === "paragraph" &&
      typeof block.attrs["paraId"] === "string" &&
      block.attrs["_sectionProperties"] == null &&
      goesWholeOnAcceptance(block));
  const reachesTable = (start: number, side: "before" | "after") => {
    let position = start;
    for (;;) {
      const $position = doc.resolve(position);
      const block =
        side === "before" ? $position.nodeBefore : $position.nodeAfter;
      if (block === null || !passes(block)) return block?.type.name === "table";
      position += side === "before" ? -block.nodeSize : block.nodeSize;
    }
  };
  return reachesTable(before, "before") && reachesTable(after, "after");
};

type FollowsParagraphPastGoneTablesOptions = {
  doc: PMNode;
  /** The boundary the walk back starts at. */
  position: number;
  /** Whether paragraphs a pending deletion takes whole stand right after it. */
  goneAfter: boolean;
  goes: (block: PMNode) => boolean;
};

/**
 * Whether, before paragraphs a pending deletion takes whole, stand tables
 * that go too and, before those, a paragraph that stays.
 */
const followsParagraphPastGoneTables = ({
  doc,
  position,
  goneAfter,
  goes,
}: FollowsParagraphPastGoneTablesOptions): boolean => {
  const at = doc.resolve(position);
  let passedGone = goneAfter;
  let passedTable = false;
  for (let index = at.index() - 1; index >= 0; index -= 1) {
    const previous = at.parent.child(index);
    if (standsBesideBlocks(previous)) continue;
    if (passedGone && goes(previous)) {
      passedTable = true;
      continue;
    }
    if (previous.type.name !== "paragraph") return false;
    if (goesWholeOnAcceptance(previous)) {
      passedGone = true;
      continue;
    }
    return passedTable && typeof previous.attrs["paraId"] === "string";
  }
  return false;
};

/**
 * What follows a join across pending paragraph deletions. A table can
 * receive the joined paragraph's content. Range boundaries hold no words.
 * A paragraph accepting keeps is the one the join meets, empty or not, as
 * the direct join meets it, unless the joined paragraph's own break is
 * already pending removal: that join already ends in it.
 */
const wordsAfterJoin = (
  blocks: readonly BlockContent[],
  breakPending: boolean,
) => {
  let removes = false;
  let reachedStandingMark = false;
  for (const block of blocks) {
    if (isBlockBoundary(block)) continue;
    if (block.type !== "paragraph")
      return (removes || breakPending) && block.type === "table"
        ? "inTable"
        : "standing";
    // Only the first surviving paragraph can carry the pending join.
    // Another paragraph keeps the table outside this join.
    if (reachedStandingMark || paragraphHoldsContentOnceAccepted(block))
      return "standing";
    reachedStandingMark = !markGoesWhenAccepted(block.pPrMark);
    if (!breakPending && reachedStandingMark) return "standing";
    removes ||= paragraphHoldsContent(block) || block.pPrMark?.kind === "del";
  }
  return removes ? "noneRemaining" : "standing";
};

type MergeIntentsAsItRunsOptions = {
  document: Document;
  story: OpStory;
  intents: readonly EditorIntent[];
  mode: FolioDocumentOperationBatch["mode"];
};

type MergeIntentsAsItRuns = {
  intents: readonly EditorIntent[];
  separator: "unchanged" | "omittedBeforeTable";
};

/**
 * A merge's intents as the batch stands in `document` when the merge runs.
 * The separator goes in at the first paragraph's end as it now stands: an
 * edit of that paragraph the batch ran first, a comment's reference among
 * them, may have changed its length. Where only paragraphs accepting removes
 * whole follow it, deletions the batch made first among them, it goes in not
 * at all: accepting leaves no words after it to separate, as the legacy
 * engine reads the document as the merge runs. A deletion the batch refuses,
 * or makes after the merge, has not taken them. Direct, the join also binds
 * to the paragraph that now follows: a paragraph the batch deleted first is no
 * longer there, so the merge joins across it, as merging after that deletion
 * does. It is refused as the merge alone is: `missingBlock` when its own
 * paragraph is gone, `unsupportedBlock` when no paragraph follows any more (a
 * table the batch put there, say). Tracked, a deleted paragraph stays, and
 * the join keeps it, unless an earlier operation joined that paragraph away.
 */
const mergeIntentsAsItRuns = ({
  document,
  story,
  intents,
  mode,
}: MergeIntentsAsItRunsOptions): MergeIntentsAsItRuns | null | undefined => {
  const join = intents.find(
    (intent): intent is Extract<EditorIntent, { type: "joinParagraphs" }> =>
      intent.type === "joinParagraphs",
  );
  if (join === undefined || findStoryBody(document, story) === undefined)
    return { intents, separator: "unchanged" };
  // A text box's paragraphs are named through the story drawing it.
  const locations = paragraphsThroughTextBoxes(document, story);
  const key = idKey(join.blockId);
  const at = locations.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === key,
  );
  const here = locations[at];
  // Tracked, the join follows its paragraph too once an earlier operation
  // took the one it named, as retracting a split joins the split's halves
  // under the second's id.
  const was = idKey(join.nextBlockId);
  const bindsToNext =
    mode === "direct" ||
    !locations.some(({ paragraph }) => idKey(paragraph.paraId ?? "") === was);
  if (here === undefined)
    return bindsToNext ? null : { intents, separator: "unchanged" };
  const end = paragraphLength(here.paragraph);
  const siblings = locateParagraphThroughTextBoxes(
    document,
    story,
    join.blockId,
  )?.blocks;
  const words =
    siblings === undefined
      ? "standing"
      : wordsAfterJoin(
          siblings.slice(here.index + 1),
          markGoesWhenAccepted(here.paragraph.pPrMark),
        );
  // A pending join can end in an empty paragraph separating tables.
  // Direct deletion clears it, tracked deletion keeps its deleted runs.
  // Neither leaves words for a separator.
  const omitBeforeTable =
    words === "inTable" &&
    here.paragraph.pPrMark?.kind === "del" &&
    editorParagraphGroupsThroughTextBoxes(document, story)
      .find(({ paragraphs }) => paragraphs.includes(here.paragraph))
      ?.paragraphs.every(
        (paragraph) => !paragraphHoldsContentOnceAccepted(paragraph),
      ) === true;
  // A comment all of whose words are pending deletion takes no separator.
  const gap = gapOutsideExhaustedComments({
    document,
    story,
    paragraph: here.paragraph,
    gap: {
      offset: end,
      zeroWidthBefore: defaultInsertionGap(here.paragraph.content, end)
        .zeroWidthBefore,
    },
  });
  const separatorAtEnd: EditorIntent[] = [];
  for (const intent of intents) {
    if (
      intent.type !== "replaceText" ||
      idKey(intent.from.blockId) !== key ||
      intent.from.offset !== intent.to.offset
    ) {
      separatorAtEnd.push(intent);
      continue;
    }
    if (words !== "noneRemaining" && !omitBeforeTable)
      separatorAtEnd.push({
        ...intent,
        from: { ...intent.from, ...gap },
        to: { ...intent.to, ...gap },
      });
  }
  const separator =
    omitBeforeTable && separatorAtEnd.length < intents.length
      ? "omittedBeforeTable"
      : "unchanged";
  if (!bindsToNext) return { intents: separatorAtEnd, separator };
  const next = locations[at + 1];
  // Range boundaries may stand between the two, where no section ends: the
  // join crosses them as resolving a mark does.
  const between = siblings?.slice(
    here.index + 1,
    next?.index ?? here.index + 1,
  );
  const follows =
    next !== undefined &&
    JSON.stringify(here.list) === JSON.stringify(next.list) &&
    (here.index + 1 === next.index ||
      (here.paragraph.sectionProperties === undefined &&
        between !== undefined &&
        between.length === next.index - here.index - 1 &&
        between.every(isBlockBoundary)));
  const nextId = follows ? next.paragraph.paraId : undefined;
  if (nextId === undefined) return undefined;
  const boundToNext = (intent: EditorIntent): EditorIntent => {
    switch (intent.type) {
      case "joinParagraphs":
        return idKey(intent.nextBlockId) === was
          ? { ...intent, nextBlockId: nextId }
          : intent;
      case "formatParagraph":
        return idKey(intent.at.blockId) === was
          ? { ...intent, at: { ...intent.at, blockId: nextId } }
          : intent;
      case "setList":
        return {
          ...intent,
          items: intent.items.map((item) =>
            idKey(item.at.blockId) === was
              ? { ...item, at: { ...item.at, blockId: nextId } }
              : item,
          ),
        };
      default:
        return intent;
    }
  };
  return { intents: separatorAtEnd.map(boundToNext), separator };
};

const LINE_BREAK_PATTERN = /\r\n|\r|\n/u;

type ResolveTableInsertionOptions = {
  operation: TableInsertion;
  /** Where the table goes in place of beside `paragraph`. */
  listStart?: ListStartPlace;
  paragraph: ProjectedParagraph;
  projection: CanonicalProjection;
  story: OpStory;
  noteReferences: NoteReferenceLabels;
  refusal: ResolutionRefusal;
  skipAlike: (
    reason: FolioAIEditSkipReason,
    message: string,
  ) => Result<never, CanonicalPublicOperationResolutionError>;
  /** The table to copy, when the batch hands one for this operation. */
  template: PMNode | undefined;
};

/**
 * A table beside the anchor, built as the legacy engine builds it (from the
 * cell texts, `buildTableNode`, or the parties, `buildSignatureTableNode`)
 * and placed where it places it. Beside a paragraph it goes as a paragraph
 * beside the anchor does (`besidePendingJoin`), or beside the paragraph as
 * it stands where no pending join reads that side: between the paragraph and
 * the block next to it, and after a container's last paragraph with the
 * empty paragraph the container ends with. From inside a table it goes
 * beside the outermost one, touching it.
 */
const resolveTableInsertion = ({
  operation,
  listStart,
  paragraph,
  projection,
  story,
  noteReferences,
  refusal,
  skipAlike,
  template,
}: ResolveTableInsertionOptions) => {
  const side = operation.position ?? "after";
  const { schema } = projection.doc.type;
  let node: PMNode | null;
  if (operation.type === "insertTable")
    node =
      (template === undefined
        ? null
        : tableFromTemplate({ schema, template })) ??
      buildTableNode({ schema, rows: operation.rows });
  else {
    if (operation.parties.length === 0)
      return skipAlike("emptyOperation", "A signature table needs a party.");
    // A comment across the whole table would cross its cells, as the
    // legacy engine finds.
    if (operation.comment !== undefined)
      return skipAlike(
        "unsupportedBlock",
        "A signature table takes no comment.",
      );
    node = buildSignatureTableNode({ schema, parties: operation.parties });
  }
  if (node === null)
    return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
  const attrs = expectTableAttrs(node);
  const formatting = tableAttrsToFormatting(attrs);
  const table: Table = {
    type: "table",
    ...(formatting === undefined ? {} : { formatting }),
    ...(attrs.columnWidths === undefined
      ? {}
      : { columnWidths: [...attrs.columnWidths] }),
    rows: standaloneTableRowsFromProseMirror(node),
  };
  type InsertedOptions = {
    place: ProjectedParagraph;
    side: "before" | "after";
    paragraphAfter: "empty" | "none";
  };
  const inserted = ({
    place,
    side: placeSide,
    paragraphAfter,
  }: InsertedOptions) => {
    const position =
      placeSide === "after"
        ? place.start + place.node.content.size
        : place.start;
    const intent: EditorIntent = {
      type: "tableBlock",
      operation: {
        type: DOCUMENT_OP_TYPES.INSERT_TABLE,
        story,
        blockId: place.blockId,
        table,
        anchor: "paragraph",
        side: placeSide,
        paragraphAfter,
      },
    };
    return Result.ok({
      type: "plain" as const,
      operation,
      intents: [intent],
      normalizations: [],
      from: position,
      to: position,
    });
  };
  const besideTable = (blockId: string, position: number) =>
    Result.ok({
      type: "plain" as const,
      operation,
      intents: [
        {
          type: "tableBlock",
          operation: {
            type: DOCUMENT_OP_TYPES.INSERT_TABLE,
            story,
            blockId,
            table,
            anchor: "table",
            side,
          },
        } satisfies EditorIntent,
      ],
      normalizations: [],
      from: position,
      to: position,
    });
  if (listStart !== undefined)
    return Result.ok({
      type: "plain" as const,
      operation,
      intents: [
        {
          type: "tableBlock",
          operation: {
            type: DOCUMENT_OP_TYPES.INSERT_TABLE,
            story,
            blockId: listStart.blockId,
            table,
            anchor: "containerStart",
          },
        } satisfies EditorIntent,
      ],
      normalizations: [],
      from: listStart.position,
      to: listStart.position,
    });
  const stopsPendingJoin = (paragraphPos: number) =>
    joinStopsAtTableAfter({
      insertedBlock: "table",
      joinBeforeTable: "runsIntoFirstCell",
      doc: projection.doc,
      paragraphPos,
      noteReferences,
    });
  const pendingJoinRefusal = () =>
    refusal(
      PENDING_JOIN_INSERTION_REFUSAL.reason,
      PENDING_JOIN_INSERTION_REFUSAL.message,
    );
  // Whether accepting runs words into a table put at `position`: the
  // paragraph before it has a break pending deletion and keeps words, or goes
  // whole and hands its place to the one before it, whose break is pending
  // deletion too, and so on: the words of the whole join run in.
  const followsDeletedBreak = (position: number) => {
    let before = blockWithItsTextBoxesBefore(projection.doc.resolve(position));
    while (
      before?.node.type.name === "paragraph" &&
      markGoesWhenAccepted(before.node.attrs["pPrMark"])
    ) {
      if (!paragraphGoes(before.node, "accept")) return true;
      before = blockWithItsTextBoxesBefore(
        projection.doc.resolve(before.position),
      );
    }
    return false;
  };
  const pendingBreakRefusal = () =>
    refusal(
      PENDING_BREAK_TABLE_REFUSAL.reason,
      PENDING_BREAK_TABLE_REFUSAL.message,
    );
  const outer = findOutermostTableBoundary(projection.doc, paragraph.start - 1);
  if (outer !== null) {
    if (stopsPendingJoin(outer[side])) return pendingJoinRefusal();
    // Before a table, walk back over blocks accepting removes whole to the
    // start of the accepted gap, as paragraph insertions before a table do.
    if (side === "before") {
      const start = insertionGap(projection.doc, outer.before, "before");
      if (start < outer.before) {
        if (stopsPendingJoin(start)) return pendingJoinRefusal();
        if (followsDeletedBreak(start)) return pendingBreakRefusal();
        const first = projection.doc.nodeAt(start);
        if (first?.type.name === "table") {
          const address = tableBlockAddress(projection, {
            table: first,
            tableStart: start + 1,
          });
          if (address !== undefined) return besideTable(address, start);
        }
        const startParagraph =
          first?.type.name === "paragraph"
            ? projection.paragraphStartingAt(start)
            : undefined;
        if (startParagraph !== undefined)
          return inserted({
            place: startParagraph,
            side: "before",
            paragraphAfter: "none",
          });
      }
    }
    // Beside the outermost table, touching it, as the legacy engine puts
    // it: addressed by a paragraph of that table's own.
    const outerTable = projection.doc.nodeAt(outer.before);
    const blockId =
      outerTable === null
        ? undefined
        : tableBlockAddress(projection, {
            table: outerTable,
            tableStart: outer.before + 1,
          });
    if (blockId === undefined)
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    return besideTable(blockId, outer[side]);
  }
  const { place } = besidePendingJoin({
    side,
    paragraph,
    projection,
    noteReferences,
  });
  const $place = projection.doc.resolve(place.start - 1);
  const neighbour =
    side === "after"
      ? projection.doc.resolve(positionAfter(place, projection.doc)).nodeAfter
      : $place.nodeBefore;
  const gap =
    side === "after" ? place.start - 1 + place.node.nodeSize : place.start - 1;
  if (stopsPendingJoin(gap)) return pendingJoinRefusal();
  // Right after a paragraph whose break is pending deletion, accepting that
  // deletion would run the paragraph's words into the table's first cell;
  // one that goes whole leaves nothing of its own to run in, but passes on
  // the words of a paragraph joining into it.
  if (side === "after" && followsDeletedBreak(gap))
    return pendingBreakRefusal();
  // Put before `place`, the table follows the paragraph before it, whose
  // pending break runs its words into the table's first cell the same way.
  if (side === "before" && followsDeletedBreak(gap))
    return pendingBreakRefusal();
  // A pending-deleted table is at the start of this accepted gap. Use its
  // before edge so a later insertion explicitly after it can stay there.
  if (side === "before") {
    const start = insertionGap(projection.doc, gap, "before");
    const pending = start < gap ? projection.doc.nodeAt(start) : null;
    if (pending?.type.name === "table") {
      const address = tableBlockAddress(projection, {
        table: pending,
        tableStart: start + 1,
      });
      if (address !== undefined) {
        if (stopsPendingJoin(start)) return pendingJoinRefusal();
        if (followsDeletedBreak(start)) return pendingBreakRefusal();
        return besideTable(address, start);
      }
    }
  }
  // After a container's last paragraph the container still ends with one.
  return inserted({
    place,
    side,
    paragraphAfter: side === "after" && neighbour === null ? "empty" : "none",
  });
};

const tableBlockAddress = (
  projection: CanonicalProjection,
  row: { table: PMNode; tableStart: number },
): string | undefined => {
  const at = tableAnchor({
    map: TableMap.get(row.table),
    table: row.table,
    tableStart: row.tableStart,
    left: 0,
    right: 0,
    top: 0,
    bottom: 0,
  });
  const addressed = at === undefined ? undefined : projection.addressAt(at);
  return addressed === undefined || addressed.isErr()
    ? undefined
    : addressed.value.blockId;
};

/**
 * A new cell's paragraphs from its text: a line break starts a new
 * paragraph, as in a new row's cells.
 */
const cellParagraphs = (text: string): Paragraph[] =>
  splitCellParagraphTexts(text).map((line) => ({
    type: "paragraph",
    content: line === "" ? [] : [{ type: "run", content: inlineText(line) }],
  }));

/** The table offsets of the cells the rectangle covers, a merged one once per slot. */
const cellsIn = (map: TableMap, rectangle: TableRectangle): number[] => {
  const cells: number[] = [];
  for (let row = rectangle.top; row < rectangle.bottom; row += 1)
    for (let column = rectangle.left; column < rectangle.right; column += 1) {
      const offset = map.map[row * map.width + column];
      if (offset !== undefined) cells.push(offset);
    }
  return cells;
};

/** Whether a cell the rectangle covers is a slot its row omits. */
const holdsOmittedSlot = (
  table: PMNode,
  map: TableMap,
  rectangle: TableRectangle,
) => {
  for (let row = rectangle.top; row < rectangle.bottom; row += 1)
    for (let column = rectangle.left; column < rectangle.right; column += 1) {
      const offset = map.map[row * map.width + column];
      const cell = offset === undefined ? null : table.nodeAt(offset);
      if (cell === null || cell.attrs["_omittedGridSlot"] != null) return true;
    }
  return false;
};

type TableStructureOperation = Extract<
  FolioDocumentOperation,
  {
    type:
      | "deleteTable"
      | "insertTableRow"
      | "deleteTableRow"
      | "insertTableColumn"
      | "deleteTableColumn"
      | "mergeTableCells"
      | "splitTableCell";
  }
>;

const isTableStructureOperation = (
  operation: FolioDocumentOperation,
): operation is TableStructureOperation =>
  operation.type === "deleteTable" ||
  operation.type === "insertTableRow" ||
  operation.type === "deleteTableRow" ||
  operation.type === "insertTableColumn" ||
  operation.type === "deleteTableColumn" ||
  operation.type === "mergeTableCells" ||
  operation.type === "splitTableCell";

type ResolveTableStructureOptions = {
  operation: TableStructureOperation;
  paragraph: ProjectedParagraph;
  projection: CanonicalProjection;
  story: OpStory;
  refusal: ResolutionRefusal;
  /** Resolve another paragraph the operation names, in the same story. */
  paragraphOf: (blockId: string) => ProjectedParagraph | undefined;
  /** The legacy engine skips an operation whose block is in no table alike. */
  notInTable: () => Result<never, CanonicalPublicOperationResolutionError>;
  /** A skip the legacy engine gives alike: no capability is missing. */
  skipAlike: (
    reason: FolioAIEditSkipReason,
    message: string,
  ) => Result<never, CanonicalPublicOperationResolutionError>;
  /** The row a new row copies, when the batch hands one for this operation. */
  template: PMNode | undefined;
  /**
   * The document's styles, which a new row's runs are read against: a run
   * formatting mark the paragraph's style already gives is not the run's own.
   */
  styles: () => StyleEngine;
  /**
   * Pre-translated logical grid column index for `deleteTableColumn` and
   * `insertTableColumn` from `BatchAddressTranslator` (batch rule "Tables").
   */
  resolvedColumnIndex?: number;
};

/**
 * A table, row or column change, addressed through the paragraph the
 * operation names, as the table edit the editor's own command lowers to. The
 * table it acts on is the innermost one holding that paragraph, as in the
 * legacy engine. A new row is the row the legacy engine builds
 * (`applyTableRowInsertion`, from the row beside it and the cell texts),
 * read off the table it leaves; the engine records it, tracked or not.
 */
const resolveTableStructure = ({
  operation,
  paragraph,
  projection,
  story,
  refusal,
  paragraphOf,
  notInTable,
  skipAlike,
  template,
  styles,
  resolvedColumnIndex,
}: ResolveTableStructureOptions) => {
  const { doc } = projection;
  const blockFrom = paragraph.start - 1;
  const row = findEnclosingTableRow(doc, blockFrom);
  if (row === null) return notInTable();
  const resolved = (intent: EditorIntent, from: number, to: number) =>
    Result.ok({
      type: "plain" as const,
      operation,
      intents: [intent],
      normalizations: [],
      from,
      to,
    });
  switch (operation.type) {
    case "deleteTable":
      return resolved(
        {
          type: "tableBlock",
          operation: {
            type: DOCUMENT_OP_TYPES.DELETE_TABLE,
            story,
            blockId: paragraph.blockId,
          },
        },
        row.tablePosition,
        row.tablePosition + row.table.nodeSize,
      );
    case "deleteTableRow":
      return resolved(
        {
          type: "tableRow",
          operation: {
            type: DOCUMENT_OP_TYPES.DELETE_ROW,
            story,
            blockId: paragraph.blockId,
          },
        },
        // The whole row: an edit inside it in the same batch overlaps.
        row.rowPosition,
        row.rowPosition + row.table.child(row.rowIndex).nodeSize,
      );
    case "deleteTableColumn": {
      const map = TableMap.get(row.table);
      let targetColumnIndex: number;
      if (resolvedColumnIndex !== undefined) {
        if (!someCellStartsAtColumn(map, resolvedColumnIndex))
          return refusal("missingBlock");
        targetColumnIndex = resolvedColumnIndex;
      } else {
        const cell = findEnclosingTableCell(doc, blockFrom);
        if (cell === null) return notInTable();
        targetColumnIndex = cell.leftColumnIndex;
      }
      // The whole table: column indices of one table shift with each
      // deletion, so another edit of that table in the batch overlaps.
      const table = {
        from: row.tablePosition,
        to: row.tablePosition + row.table.nodeSize,
      };
      // Removing a table's only column removes the table.
      if (map.width === 1)
        return resolved(
          {
            type: "tableBlock",
            operation: {
              type: DOCUMENT_OP_TYPES.DELETE_TABLE,
              story,
              blockId: paragraph.blockId,
            },
          },
          table.from,
          table.to,
        );
      const column = {
        left: targetColumnIndex,
        right: targetColumnIndex + 1,
      };
      // The table is addressed by a paragraph the deletion keeps, as the
      // editor's column deletion addresses it.
      const at = tableAnchor(
        {
          map,
          table: row.table,
          tableStart: row.tableStart,
          ...column,
          top: 0,
          bottom: 0,
        },
        column,
      );
      const addressed = at === undefined ? undefined : projection.addressAt(at);
      if (addressed === undefined || addressed.isErr())
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      const { blockId } = addressed.value;
      return resolved(
        {
          type: "table",
          operation: {
            type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
            story,
            blockId,
            column: targetColumnIndex,
          },
        },
        table.from,
        table.to,
      );
    }
    case "insertTableColumn": {
      const map = TableMap.get(row.table);
      let columnIndex: number;
      if (resolvedColumnIndex !== undefined) {
        if (!someCellBordersColumn(map, resolvedColumnIndex))
          return refusal("missingBlock");
        columnIndex = resolvedColumnIndex;
      } else {
        const insertion = findTableColumnInsertion({
          doc,
          blockFrom,
          position: operation.position ?? "after",
        });
        if (insertion === null) return notInTable();
        columnIndex = insertion.columnIndex;
      }
      const columnCount = operation.columnCount ?? 1;
      const overflow = describeUnplacedCellTexts({
        cellTexts: operation.cellTexts,
        capacity:
          getInsertedPhysicalColumnRows(map, row.table, columnIndex).length *
          columnCount,
        target: "column",
      });
      if (overflow !== null) return refusal("payloadDoesNotFit", overflow);
      const blockId = tableBlockAddress(projection, row);
      if (blockId === undefined)
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      const intent: EditorIntent = {
        type: "table",
        operation: {
          type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
          story,
          blockId,
          column: columnIndex,
          // The neighbour's width, as the legacy engine gives it; a table
          // that states no grid keeps none, whatever the width.
          width: insertedColumnWidth(row.table, columnIndex) ?? 1,
          // The columns of one operation share the table's one grid change.
          ...(columnCount === 1 ? {} : { count: columnCount }),
        },
        ...(operation.cellTexts === undefined
          ? {}
          : { cellContent: operation.cellTexts.map(cellParagraphs) }),
      };
      return resolved(
        intent,
        row.tablePosition,
        row.tablePosition + row.table.nodeSize,
      );
    }
    case "mergeTableCells": {
      const start = findEnclosingTableCell(doc, blockFrom);
      if (start === null) return notInTable();
      const map = TableMap.get(row.table);
      let rectangle: TableRectangle;
      if (operation.rowCount === undefined) {
        const end = paragraphOf(operation.endBlockId);
        if (end === undefined) return refusal("missingBlock");
        const corner = findEnclosingTableCell(doc, end.start - 1);
        if (corner === null || corner.tablePosition !== start.tablePosition)
          return skipAlike(
            "unsupportedBlock",
            "The merge's corners are not in one table.",
          );
        rectangle = {
          left: Math.min(start.leftColumnIndex, corner.leftColumnIndex),
          top: Math.min(start.topRowIndex, corner.topRowIndex),
          right: Math.max(start.rightColumnIndex, corner.rightColumnIndex),
          bottom: Math.max(start.bottomRowIndex, corner.bottomRowIndex),
        };
      } else {
        rectangle = {
          left: start.leftColumnIndex,
          top: start.topRowIndex,
          right: start.rightColumnIndex,
          bottom: start.topRowIndex + operation.rowCount,
        };
        if (
          rectangle.right - rectangle.left !== 1 ||
          rectangle.bottom > map.height ||
          operation.rowCount < 2
        )
          return skipAlike(
            "unsupportedBlock",
            "A downward merge needs one column and existing rows.",
          );
      }
      if (
        rectangle.right - rectangle.left === 1 &&
        rectangle.bottom - rectangle.top === 1
      )
        return skipAlike(
          "noopOperation",
          "A merge of one cell changes nothing.",
        );
      if (
        tableRectangleCutsMergedCell(map, rectangle) ||
        holdsOmittedSlot(row.table, map, rectangle)
      )
        return skipAlike(
          "unsupportedBlock",
          "The merge would cut a merged or omitted cell.",
        );
      if (new Set(cellsIn(map, rectangle)).size < 2)
        return skipAlike(
          "unsupportedBlock",
          "The merge covers a single merged cell.",
        );
      const blockId = tableBlockAddress(projection, row);
      if (blockId === undefined)
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      return resolved(
        {
          type: "table",
          operation: {
            type: DOCUMENT_OP_TYPES.MERGE_CELLS,
            story,
            blockId,
            ...rectangle,
          },
        },
        row.tablePosition,
        row.tablePosition + row.table.nodeSize,
      );
    }
    case "splitTableCell": {
      const cell = findEnclosingTableCell(doc, blockFrom);
      if (cell === null) return notInTable();
      if (
        cell.rightColumnIndex - cell.leftColumnIndex === 1 &&
        cell.bottomRowIndex - cell.topRowIndex === 1
      )
        return skipAlike(
          "noopOperation",
          "A one-row, one-column cell has nothing to split.",
        );
      // The cell is addressed by its own paragraph, the merge's first.
      return resolved(
        {
          type: "table",
          operation: {
            type: DOCUMENT_OP_TYPES.SPLIT_CELL,
            story,
            blockId: paragraph.blockId,
          },
        },
        row.tablePosition,
        row.tablePosition + row.table.nodeSize,
      );
    }
    case "insertTableRow": {
      const side = operation.position ?? "after";
      const insertion = findTableRowInsertion({
        doc,
        blockFrom,
        position: side,
      });
      if (insertion === null) return notInTable();
      const overflow = describeUnplacedCellTexts({
        cellTexts: operation.cellTexts,
        capacity: insertion.cells.length,
        target: "row",
      });
      if (overflow !== null) return refusal("payloadDoesNotFit", overflow);
      const built = applyTableRowInsertion({
        tr: EditorState.create({ doc }).tr,
        insertion,
        cellTexts: operation.cellTexts,
        revision: null,
        ...(template === undefined ? {} : { template }),
      });
      if (built.type !== "applied")
        return refusal("unsupportedBlock", undefined, INTERNAL);
      const table = built.transaction.doc.nodeAt(
        built.transaction.mapping.map(row.tablePosition, -1),
      );
      if (table === null || table.type.name !== "table")
        return refusal("unsupportedBlock", undefined, INTERNAL);
      const index = side === "before" ? row.rowIndex : row.rowIndex + 1;
      const rows = standaloneTableRowsFromProseMirror(table, styles());
      const inserted = rows[index];
      if (inserted === undefined)
        return refusal("unsupportedBlock", undefined, INTERNAL);
      // A row above one that goes and only continues merges stands inside all
      // of them: accepted, it would hold no cell of its own and hide its text.
      const below = rows[index + 1];
      if (
        below?.structuralChange?.type === "tableRowDeletion" &&
        below.cells.every(
          ({ formatting }) =>
            tableCellVerticalMerge(formatting?.vMerge) ===
            TABLE_CELL_VERTICAL_MERGES.CONTINUE,
        )
      )
        return refusal("pendingTableChange");
      const {
        structuralChange: _structuralChange,
        propertyChanges: _propertyChanges,
        ...plainRow
      } = inserted;
      const plain = {
        ...plainRow,
        cells: plainRow.cells.map(
          ({
            structuralChange: _cellStructuralChange,
            propertyChanges: _cellPropertyChanges,
            ...plainCell
          }) => plainCell,
        ),
      };
      return resolved(
        {
          type: "tableRow",
          operation: {
            type: DOCUMENT_OP_TYPES.INSERT_ROW,
            story,
            blockId: paragraph.blockId,
            at: index,
            row: plain,
          },
        },
        insertion.rowPosition,
        insertion.rowPosition,
      );
    }
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

/**
 * The operations a canonical suggestion can carry: the legacy engine's;
 * splits and merges, which the canonical session records as tracked paragraph
 * marks stamped with the suggestion; and comments, which it holds as proposed
 * by the suggestion until it is accepted or rejected.
 */
const CANONICAL_SUGGESTED_OPERATION_TYPES: ReadonlySet<
  FolioDocumentOperation["type"]
> = new Set<FolioDocumentOperation["type"]>([
  ...SUGGESTED_SUPPORTED_OPERATION_TYPES,
  "splitBlock",
  "mergeBlockWithNext",
  "commentOnRange",
  "commentOnBlock",
]);

/** The operations that only add marks over text: formatting and comments. */
const ANNOTATING_OPERATION_TYPES: ReadonlySet<FolioDocumentOperation["type"]> =
  new Set<FolioDocumentOperation["type"]>([
    "formatRange",
    "commentOnRange",
    "commentOnBlock",
  ]);

type ExecutedListedBatch = {
  /** The batch as listed, an unpaired half without its move id. */
  listed: FolioDocumentOperationBatch;
  /** The move ids whose two halves ran as one relocation. */
  moves: ReadonlySet<string>;
  run: RunListedBatchResult;
};

/** The move ids that name exactly one deletion and one insertion. */
const pairedMoveIds = ({
  mode,
  operations,
}: FolioDocumentOperationBatch): ReadonlySet<string> => {
  const halves = new Map<string, FolioDocumentOperation[]>();
  for (const operation of operations) {
    const moveId = blockMoveId(operation);
    if (moveId === undefined) continue;
    halves.set(moveId, [...(halves.get(moveId) ?? []), operation]);
  }
  const paired = new Set<string>();
  for (const [moveId, named] of halves) {
    const sources = named.filter(({ type }) => type === "deleteBlock");
    const source = sources.at(0);
    if (sources.length !== 1 || source === undefined || named.length !== 2)
      continue;
    // A suggested destination before its own source would cut the move.
    const beforeItsSource = named.some(
      (operation) =>
        operation.type === "insertBeforeBlock" &&
        source.type === "deleteBlock" &&
        operation.blockId === source.blockId,
    );
    if (mode === "suggested" && beforeItsSource) continue;
    paired.add(moveId);
  }
  return paired;
};

/**
 * The operations as they run (batch rule "Moves"): a relocation takes effect
 * where its later half is listed, so its earlier half runs right before that.
 */
const inRunningOrder = (
  operations: readonly FolioDocumentOperation[],
): readonly FolioDocumentOperation[] => {
  const waiting = new Map<string, FolioDocumentOperation>();
  return operations.flatMap((operation, index) => {
    const moveId = blockMoveId(operation);
    if (moveId === undefined) return [operation];
    const earlier = waiting.get(moveId);
    if (earlier !== undefined) return [earlier, operation];
    waiting.set(moveId, operation);
    return operations
      .slice(index + 1)
      .some((later) => blockMoveId(later) === moveId)
      ? []
      : [operation];
  });
};

/** A block operation without the move it names: a plain insertion or deletion. */
const withoutMove = (
  operation: FolioDocumentOperation,
): FolioDocumentOperation => {
  if (
    operation.type !== "deleteBlock" &&
    operation.type !== "insertAfterBlock" &&
    operation.type !== "insertBeforeBlock"
  )
    return operation;
  const { moveId: _moveId, ...plain } = operation;
  return plain;
};

/** The move a block operation names, if it is a half of one. */
const blockMoveId = (operation: FolioDocumentOperation): string | undefined =>
  operation.type === "deleteBlock" ||
  operation.type === "insertAfterBlock" ||
  operation.type === "insertBeforeBlock"
    ? operation.moveId
    : undefined;

/** `run` with `type` stated beneath what the run states itself. */
const inType = (type: TextFormatting | undefined, run: Run): Run =>
  type === undefined
    ? run
    : { ...run, formatting: { ...type, ...run.formatting } };

/**
 * A line as runs: paired `**bold**` and `***bold italic***` markers state
 * that emphasis on their words, as the default engine reads them; `type` is
 * what every run states beside it.
 */
const emphasisRuns = (line: string, type: TextFormatting | undefined): Run[] =>
  parseInlineEmphasisRuns(line).flatMap(({ text, bold, italic }): Run[] => {
    const content = inlineText(text);
    if (content.length === 0) return [];
    return [
      inType(type, {
        type: "run",
        content,
        ...(bold || italic
          ? {
              formatting: {
                ...(bold ? { bold } : {}),
                ...(italic ? { italic } : {}),
              },
            }
          : {}),
      }),
    ];
  });

/** Words of a replacement its emphasis markers mark, by offset in the words it writes. */
type EmphasizedSpan = { start: number; end: number; patch: RunPropsPatch };

/**
 * The spans of the words a replacement writes that its paired `**bold**` and
 * `***bold italic***` markers mark, and the emphasis each states.
 */
const emphasizedSpans = (
  emphasis: readonly InlineEmphasisRun[] | undefined,
): EmphasizedSpan[] => {
  const spans: EmphasizedSpan[] = [];
  let offset = 0;
  for (const { text, bold, italic } of emphasis ?? []) {
    const end = offset + text.length;
    if (end > offset && (bold || italic))
      spans.push({
        start: offset,
        end,
        patch: {
          ...(bold ? { bold: true } : {}),
          ...(italic ? { italic: true } : {}),
        },
      });
    offset = end;
  }
  return spans;
};

/** A plan that replaces the whole match, its words standing together. */
const rewriteWhole = (source: string, target: string) => [
  { start: 0, end: source.length, text: target },
];

/**
 * Paragraph properties kept by a replacement that drops the paragraph's
 * formatting: the review records of its numbering, which only resolving
 * them retires.
 */
const NUMBERING_REVIEW_RECORDS: ReadonlySet<string> = new Set([
  "numberingChangeXml",
  "numberingInsertionXml",
]);

/**
 * The patch a replacement that drops the paragraph's formatting writes:
 * every property the paragraph states goes, as the default engine writes a
 * fresh paragraph, save the review records of its numbering.
 */
const droppedParagraphFormatting = (
  formatting: ParagraphFormatting | undefined,
): ParagraphPropsPatch => {
  const patch: Record<string, null> = {};
  for (const key of Object.keys(formatting ?? {}))
    if (!NUMBERING_REVIEW_RECORDS.has(key)) patch[key] = null;
  // Every key is a ParagraphFormatting field set to null.
  return patch as ParagraphPropsPatch;
};

const inlineText = (line: string): Run["content"] =>
  line.split(/(\t|\r\n|\r|\n)/u).flatMap((part): Run["content"] => {
    if (part === "\t") return [{ type: "tab" }];
    if (LINE_BREAK_PATTERN.test(part)) return [{ type: "break" }];
    return part === "" ? [] : [{ type: "text", text: part }];
  });

type ResolveBlockDeletionOptions = {
  operation: Extract<FolioDocumentOperation, { type: "deleteBlock" }>;
  noteReferences: NoteReferenceLabels;
  paragraph: ProjectedParagraph;
  projection: CanonicalProjection;
  projectionStory: OpStory;
  doc: PMNode;
  tracked: boolean;
  /** Whether the tracked deletion is a suggestion. */
  suggested: boolean;
  refusal: ResolutionRefusal;
};

type CanonicalPublicOperationsOptions = {
  /** A reviewer retains issued revision ids across decisions and undo. */
  revisionHistory?: {
    readonly next: number;
    readonly ids: ReadonlySet<number>;
  };
  session: CanonicalSession;
  getState: (story: OpStory) => EditorState | null;
  /** The host's snapshot of a state, naming blocks as its readers do. */
  snapshotState: (state: EditorState) => FolioAIEditSnapshot;
  publish: (commit: CanonicalCommit) => boolean;
  /** How many batches stay undoable; older handles are `unknownHandle`. */
  undoLimit: number;
};

type PublicOperationStaging = ReturnType<
  CanonicalSession["beginVerifiedOperationStaging"]
>;
type VerifiedOperation = Parameters<
  PublicOperationStaging["append"]
>[0][number];

type IntentAllocation = InferOk<
  ReturnType<ReturnType<typeof createEditorIntentIdAllocator>>
>;

type CompilePublicIntentsOptions = {
  document: Document;
  intents: readonly EditorIntent[];
  mode: "direct" | "tracked-changes";
  author: string;
  date: string;
  /** The pending suggestion the records belong to, in suggested mode. */
  suggestionId?: string | undefined;
  nextRevisionId: number;
  allocate: ReturnType<typeof createEditorIntentIdAllocator>;
  /** Paragraph identities the session has consumed, retired ones included. */
  reservedBlockIds: ReadonlySet<string>;
  /**
   * The ids the session may mint, when it holds a lease: revision ids then
   * come from the allocator's leased ones rather than one contiguous range.
   */
  idLease: IdLease | undefined;
  /** A window-owned paragraph allocation, independent of the session revision lease. */
  paragraphAllocationLease?: IdLease;
  allocations?: readonly IntentAllocation[];
  verifyBatch?: PublicOperationStaging["applyBatch"];
  /** The story the intents edit. */
  story: OpStory;
};

const PROPERTY_FOLDING_INTENTS: ReadonlySet<EditorIntent["type"]> = new Set([
  "joinParagraphs",
  "splitParagraph",
  "formatParagraph",
  "setList",
  "deleteParagraphs",
]);

/** Each paragraph property change of the story, by revision id. */
const propertyChangesById = (document: Document, story: OpStory) =>
  new Map(
    paragraphsThroughTextBoxes(document, story).flatMap(
      ({ paragraph }) =>
        paragraph.propertyChanges?.map(
          (change) => [change.info.id, change] as const,
        ) ?? [],
    ),
  );

// Bound the generic allocator's prospective paragraph lookup and keep
// the unrestricted revision/control ranges of an unleased editor.
/**
 * Room past the highest revision or annotation id below which a batch draws
 * its revision ids from the free ones instead: more than any one batch asks.
 */
const REVISION_ID_WRAP_HEADROOM = 1 << 16;

/**
 * A lease of every id, but for revisions only the ones no revision record or
 * annotation holds, lowest first.
 */
const wrappedRevisionLease = (taken: ReadonlySet<number>): IdLease => {
  const blocks: IdBlock[] = Object.values(ID_LEASE_KINDS)
    .filter((kind) => kind !== ID_LEASE_KINDS.REVISION)
    .map((kind) => ({ kind, start: 1, end: ID_KIND_LIMITS[kind] }));
  let start = 1;
  for (const id of [...taken].toSorted((left, right) => left - right)) {
    if (id < start) continue;
    if (id > start)
      blocks.push({ kind: ID_LEASE_KINDS.REVISION, start, end: id });
    start = id + 1;
  }
  const end = ID_KIND_LIMITS[ID_LEASE_KINDS.REVISION];
  if (start < end) blocks.push({ kind: ID_LEASE_KINDS.REVISION, start, end });
  return { blocks };
};

const allocatorLeaseForParagraphs = (paragraphLease: IdLease | undefined) =>
  paragraphLease === undefined
    ? undefined
    : {
        blocks: [
          ...paragraphLease.blocks,
          {
            kind: ID_LEASE_KINDS.REVISION,
            start: 1,
            end: ID_KIND_LIMITS.revision,
          },
          {
            kind: ID_LEASE_KINDS.CONTROL,
            start: 1,
            end: ID_KIND_LIMITS.control,
          },
        ],
      };

type PrimaryRevisionIdOptions = {
  operation: FolioDocumentOperation;
  /** The intents as the operation ran. */
  intents: readonly EditorIntent[];
  /** The document after the operation. */
  document: Document;
  revisionIds: readonly number[];
};

/**
 * The revision an applied operation names as its own: a tracked merge's is
 * the paragraph-mark deletion that is the merge, not the separator it types;
 * any other operation's is its first record.
 */
const primaryRevisionId = ({
  operation,
  intents,
  document,
  revisionIds,
}: PrimaryRevisionIdOptions): number | undefined => {
  const join =
    operation.type === "mergeBlockWithNext"
      ? intents.find(
          (
            intent,
          ): intent is Extract<EditorIntent, { type: "joinParagraphs" }> =>
            intent.type === "joinParagraphs",
        )
      : undefined;
  const mark =
    join === undefined
      ? undefined
      : locateParagraphThroughTextBoxes(document, join.story, join.blockId)
          ?.paragraph.pPrMark;
  const deletion =
    mark?.kind === "del" ? mark.info.id : mark?.deletion?.info.id;
  return deletion !== undefined && revisionIds.includes(deletion)
    ? deletion
    : revisionIds.at(0);
};

/** A moment other than `date`: what a call of its own would be stamped with. */
const anotherMoment = (date: string): string =>
  new Date(Date.parse(date) + 1000).toISOString();

const compilePublicIntents = (options: CompilePublicIntentsOptions) => {
  const {
    intents,
    mode,
    author,
    date,
    suggestionId,
    allocate,
    reservedBlockIds,
    idLease,
    paragraphAllocationLease,
    allocations: admittedAllocations,
    verifyBatch,
    story,
  } = options;
  let { document, nextRevisionId } = options;
  // Each application below settles at its own end: each is its own batch.
  const batches: (readonly DocumentOp[])[] = [];
  const recorded: RecordedRevisionIds[] = [];
  const verifiedBatches: VerifiedOperation[] = [];
  const absorbed: ParagraphAbsorption[] = [];
  const source = document;
  // The changes pending joins of earlier operations of the batch own, under
  // this operation's stamp. The compiler refuses a fold into a join's change
  // from another stamp, as one at a time; stamped alike, it would take these
  // over. An intent that changes or drops one is therefore compiled again
  // under another stamp, and refused where that is refused. Only intents
  // that set, join, split or delete paragraphs reach those changes.
  const standing =
    mode === "direct" ||
    !intents.some((intent) => PROPERTY_FOLDING_INTENTS.has(intent.type))
      ? []
      : [...propertyChangesById(source, story)].flatMap(([id, change]) =>
          change.resolvesWith !== undefined &&
          change.info.author === author &&
          change.info.date === date &&
          change.info.suggestionId === suggestionId
            ? [[id, JSON.stringify(change)] as const]
            : [],
        );
  // The paragraph each tracked join of this operation deletes the mark of,
  // by the paragraph it keeps: properties the operation sets there belong to
  // that join.
  const joinedInto = new Map<string, string>();
  // A split's new half takes the id allocated here, not the one it resolved
  // with: a later intent naming that half names the allocated one.
  const allocated = new Map<string, string>();
  const allocations: IntentAllocation[] = [];
  for (const [intentIndex, sourceIntent] of intents.entries()) {
    const paragraphLease =
      sourceIntent.type === "insertParagraphs"
        ? paragraphAllocationLease
        : undefined;
    let ids = admittedAllocations?.at(intentIndex);
    if (admittedAllocations === undefined) {
      const allocation = allocate(
        document,
        sourceIntent,
        idLease ?? allocatorLeaseForParagraphs(paragraphLease),
      );
      if (allocation.isErr()) return Result.err(allocation.error);
      ids = allocation.value;
    }
    if (ids === undefined) panic("An admitted intent lost its allocation.");
    allocations.push(ids);
    const compilerLease = idLease ?? paragraphLease;
    const leased =
      compilerLease === undefined ? {} : { idLease: compilerLease };
    let intent: EditorIntent = sourceIntent;
    if (sourceIntent.type === "splitParagraph") {
      allocated.set(sourceIntent.newBlockId, ids.newBlockId);
      intent = {
        type: "splitParagraph",
        at: sourceIntent.at,
        ...(sourceIntent.to === undefined ? {} : { to: sourceIntent.to }),
        ...(sourceIntent.newHalf === undefined
          ? {}
          : { newHalf: sourceIntent.newHalf }),
        newBlockId: ids.newBlockId,
      };
    } else if (sourceIntent.type === "formatParagraph") {
      const blockId = allocated.get(sourceIntent.at.blockId);
      if (blockId !== undefined)
        intent = { ...sourceIntent, at: { ...sourceIntent.at, blockId } };
    }
    const firstRevisionId = nextRevisionId;
    const revisionIds =
      idLease === undefined
        ? ids.newIds.revision.map((_, index) => firstRevisionId + index + 1)
        : ids.newIds.revision;
    const compiled = compileEditorIntent(document, {
      intent,
      ...(intent.type === "replaceText" &&
      intent.formattingSources !== undefined
        ? { replacementFormattingDocument: source }
        : {}),
      // An operation's text is body text: it never continues a note reference.
      typedFormatting: TYPED_TEXT_FORMATTING.BODY_TEXT,
      mode:
        mode === "direct"
          ? {
              type: "editing",
              newIds: ids.newIds,
              reservedBlockIds,
              ...leased,
            }
          : {
              type: "suggesting",
              reservedBlockIds,
              ...leased,
              revision: {
                id: idLease === undefined ? firstRevisionId : ids.revisionId,
                author,
                date,
                ...(suggestionId === undefined ? {} : { suggestionId }),
              },
              newIds: { control: ids.newIds.control, revision: revisionIds },
            },
    });
    if (compiled.isErr()) return Result.err(compiled.error);
    const verified =
      verifyBatch === undefined
        ? undefined
        : verifyBatch(document, compiled.value.ops);
    let applied: VerifiedOperation;
    if (verified === undefined) {
      const unverified = applyDocumentOps(document, compiled.value.ops);
      if (unverified.isErr()) return Result.err(unverified.error);
      absorbed.push(...(unverified.value.touched.absorbed ?? []));
      applied = {
        ...unverified.value,
        absorbed: unverified.value.touched.absorbed,
      };
    } else {
      if (verified.isErr()) return Result.err(verified.error);
      absorbed.push(...(verified.value.absorbed ?? []));
      applied = verified.value;
    }
    // An intent the document already satisfies is a no-op.
    if (applied.document === document) continue;
    if (verifyBatch !== undefined) verifiedBatches.push(applied);
    // The notes whose last live reference the intent's tracked deletion
    // took go with it, as operations of their own beside the intent's. A
    // comparison states each note's own changes as a story of its own, as
    // the legacy reviewer does.
    let after = readModel(applied.document);
    const noteDeletion =
      mode === "direct" || noteReferenceEditsAllowed()
        ? undefined
        : noteDeletionOps({
            before: document,
            after,
            stamp: {
              id: idLease === undefined ? firstRevisionId : ids.revisionId,
              author,
              date,
              ...(suggestionId === undefined ? {} : { suggestionId }),
            },
            revisionIds,
          });
    if (noteDeletion?.isErr() === true) return Result.err(noteDeletion.error);
    const notes = noteDeletion?.unwrap();
    const appliedRevisions = [...applied.revisions];
    if (notes !== undefined && notes.ops.length > 0) {
      if (verifyBatch !== undefined) {
        const noted = verifyBatch(after, notes.ops);
        if (noted.isErr()) return Result.err(noted.error);
        verifiedBatches.push(noted.value);
        after = readModel(noted.value.document);
        appliedRevisions.push(...noted.value.revisions);
      } else {
        const noted = applyDocumentOps(after, notes.ops);
        if (noted.isErr()) return Result.err(noted.error);
        after = noted.value.document;
        appliedRevisions.push(...notes.revisions);
      }
    }
    document = after;
    const now =
      standing.length === 0 ? undefined : propertyChangesById(after, story);
    if (
      now !== undefined &&
      standing.some(([id, change]) => JSON.stringify(now.get(id)) !== change)
    ) {
      const alone = refusalUnderAnotherStamp({
        ...options,
        intents: intents.slice(0, intentIndex + 1),
        allocations,
      });
      if (alone !== undefined) return Result.err(alone);
    }
    batches.push(compiled.value.ops);
    if (notes !== undefined && notes.ops.length > 0) batches.push(notes.ops);
    recorded.push({ revisions: appliedRevisions, folded: applied.folded });
    for (const id of appliedRevisions)
      nextRevisionId = Math.max(nextRevisionId, id + 1);
    // A record the intent cuts in two (a pending insertion split by an edit
    // inside it) takes one of the offered ids without being one of the
    // intent's revisions: the next intent starts past every offered id the
    // package now holds.
    if (idLease === undefined && mode !== "direct")
      for (const id of revisionIds)
        if (
          id >= nextRevisionId &&
          packageHoldsRevisionId(document.package, id)
        )
          nextRevisionId = id + 1;
    if (mode === "direct") continue;
    if (sourceIntent.type === "joinParagraphs")
      joinedInto.set(idKey(sourceIntent.nextBlockId), sourceIntent.blockId);
    if (intent.type !== "formatParagraph") continue;
    const joined = joinedInto.get(idKey(intent.at.blockId));
    if (joined === undefined) continue;
    const properties = compiled.value.ops.find(
      (op) => op.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    );
    if (properties === undefined) continue;
    const link = joinPropertyChangeLink({
      before: source,
      after: document,
      story: intent.at.story,
      blockId: joined,
      propertiesBlockId: properties.blockId,
    });
    if (link === undefined) continue;
    const linked = applyDocumentOps(document, [link]);
    if (linked.isErr()) return Result.err(linked.error);
    document = readModel(linked.value.document);
    batches.push([link]);
  }
  return Result.ok({
    document,
    batches,
    ...combineRecordedRevisions(recorded),
    nextRevisionId,
    allocations,
    verifiedBatches,
    absorbed,
  });
};

/**
 * Why these intents are refused as a call of their own, whose stamp no
 * earlier change carries; undefined when they are not.
 */
const refusalUnderAnotherStamp = ({
  verifyBatch: _verifyBatch,
  ...options
}: CompilePublicIntentsOptions): DocumentOpRefusal | undefined => {
  const alone = compilePublicIntents({
    ...options,
    date: anotherMoment(options.date),
  });
  return alone.isErr() ? alone.error : undefined;
};

const CanonicalPublicOperationResolutionErrorBase: TaggedErrorClass<"CanonicalPublicOperationResolutionError"> =
  TaggedError("CanonicalPublicOperationResolutionError");

class CanonicalPublicOperationResolutionError extends CanonicalPublicOperationResolutionErrorBase<{
  message: string;
  reason: FolioAIEditSkipReason;
  /**
   * What the skip tells the caller beyond its reason; `undefined` when the
   * reason says it all, as the legacy engine reports such a skip.
   */
  detail: string | undefined;
  /**
   * Why the session refused it, reported as the skip's `canonicalRefusal`;
   * absent for an operation the legacy engine skips alike, under the reason
   * alone, such as a row operation whose block is in no table.
   */
  ground?: CanonicalRefusalGround;
  /**
   * The modes the refusal holds in: `"trackedMode"` for an operation the
   * tracked vocabulary has no record for, which applies directly. Absent, it
   * holds in every mode.
   */
  refusedIn?: "everyMode" | "trackedMode";
}> {}

type MergeFormattingConflictOptions = {
  before: Document;
  after: Document;
  story: OpStory;
  ops: readonly DocumentOp[];
  author: string;
};

/** Both the tracked join and a subsequent property alignment may write the survivor. */
const overwritesForeignMergeFormatting = ({
  before,
  after,
  story,
  ops,
  author,
}: MergeFormattingConflictOptions): boolean => {
  const targets = new Set<string>();
  for (const op of ops) {
    if (op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS) targets.add(op.nextBlockId);
    if (op.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS)
      targets.add(op.blockId);
  }
  const foreignChanges = (paragraph: Paragraph) =>
    paragraph.propertyChanges?.filter(({ info }) => info.author !== author) ??
    [];
  const pending = paragraphsThroughTextBoxes(before, story).flatMap(
    ({ paragraph }) => {
      if (paragraph.paraId === undefined || !targets.has(paragraph.paraId))
        return [];
      const changes = foreignChanges(paragraph);
      return changes.length === 0 ? [] : [[paragraph.paraId, changes] as const];
    },
  );
  if (pending.length === 0) return false;
  const survivors = new Map(
    paragraphsThroughTextBoxes(after, story).map(({ paragraph }) => [
      paragraph.paraId,
      paragraph,
    ]),
  );
  return pending.some(([id, revisions]) => {
    const survivor = survivors.get(id);
    return (
      survivor === undefined ||
      JSON.stringify(revisions) !== JSON.stringify(foreignChanges(survivor))
    );
  });
};

type ResolveCanonicalPublicOperationOptions = {
  operation: FolioDocumentOperation;
  /**
   * Where an insertion goes in place of beside the block it names: the
   * start of a list, which no block names (`restatedBesideEmptyControl`).
   */
  listStart?: ListStartPlace;
  options: CanonicalPublicOperationOptions;
  state: EditorState;
  story: OpStory;
  diff: ReturnType<typeof wordDiffSessionFromOptions>["diff"];
  /** Whether the batch records its edits as revisions. */
  tracked: boolean;
  /** Whether the batch records its edits as suggestions. */
  suggested: boolean;
  /** A new list of one kind for this operation, minted after the batch's earlier ones. */
  mintList: ReturnType<typeof createBatchListMinter>;
  /** The document as the operations before this one leave it. */
  liveProjection: CanonicalProjection;
  liveDocument: Document;
  /** Note references of `liveProjection.doc`. */
  liveNoteReferences: NoteReferenceLabels;
  /** The block ids taken, including those minted earlier in the batch. */
  liveReservedBlockIds: ReadonlySet<string>;
  /** Live clean-text range already translated from the snapshot in the batch's story. */
  resolvedRange?: { readonly startOffset: number; readonly endOffset: number };
  resolvedColumnIndex?: number;
};

/**
 * The stated numbering a request names, minting its new list once for the
 * operation, as the legacy engine allocates one instance per operation.
 */
const statedNumbering = (
  numbering: FolioAIListNumbering | undefined,
  mint: ReturnType<typeof createBatchListMinter>,
): { numbering?: FolioContentStatedNumbering; newList?: NewListInstance } => {
  if (numbering === undefined) return {};
  if (numbering.kind !== "newList") return { numbering };
  const minted = mint(numbering);
  return {
    numbering: paragraphNumberingReference({
      numId: minted.numId,
      ilvl: numbering.level ?? 0,
    }),
    newList: minted.newList,
  };
};

/**
 * Whether the story's editor document holds the paragraph `blockId`. One the
 * session's projection does not address still exists: a text box's
 * paragraphs belong to its shape, not to the story, so no story operation
 * reaches them.
 */
const holdsParagraph = (doc: PMNode, blockId: string): boolean => {
  let found = false;
  doc.descendants((node) => {
    if (found) return false;
    if (node.type.name === "paragraph" && node.attrs["paraId"] === blockId)
      found = true;
    return !found && !node.isTextblock;
  });
  return found;
};

/** Where a block the source leaves empty stands in the story's document. */
type EmptyControlSpan = { before: number; after: number };

/**
 * The content control or custom XML element the source leaves empty whose
 * filler paragraph `blockId` names, or `undefined`. The filler has no source
 * and no id of its own: a snapshot names it by the positional id the legacy
 * engine mints for it (`ensureParaIdsInDoc`), and positions in that copy are
 * the document's.
 */
const emptyControlOfFiller = (
  doc: PMNode,
  blockId: string,
): EmptyControlSpan | undefined => {
  const minted = ensureParaIdsInDoc(doc);
  if (minted === doc) return undefined;
  let filler: number | undefined;
  minted.descendants((node, position) => {
    if (filler !== undefined) return false;
    if (node.type.name !== "paragraph") return true;
    if (node.attrs["paraId"] === blockId) filler = position;
    return false;
  });
  if (filler === undefined || doc.nodeAt(filler)?.attrs["paraId"] != null)
    return undefined;
  const $filler = doc.resolve(filler);
  const control = $filler.parent;
  if (
    (control.type.name !== "blockSdt" &&
      control.type.name !== "blockCustomXml") ||
    control.attrs["_originallyEmpty"] !== true
  )
    return undefined;
  return { before: $filler.before(), after: $filler.after() };
};

/**
 * The empty control that starts the list holding `blockId`, past what an
 * earlier operation of a batch put before it.
 */
const emptyControlStartingList = (
  projection: CanonicalProjection,
  blockId: string,
): EmptyControlSpan | undefined => {
  const paragraph = projection.paragraph(blockId);
  if (paragraph === undefined) return undefined;
  const $paragraph = projection.doc.resolve(paragraph.start - 1);
  let control: EmptyControlSpan | undefined;
  $paragraph.parent.forEach((child, offset) => {
    if (control !== undefined || child.attrs["_originallyEmpty"] !== true)
      return;
    const before = $paragraph.start() + offset;
    control = { before, after: before + child.nodeSize };
  });
  return control;
};

type BesideEmptyControlOptions = {
  operation: FolioDocumentOperation;
  control: EmptyControlSpan;
  projection: CanonicalProjection;
};

type BesideEmptyControl =
  | { type: "beside"; operation: FolioDocumentOperation }
  | {
      type: "listStart";
      operation: FolioDocumentOperation;
      listStart: ListStartPlace;
    }
  | { type: "refused"; message: string };

/** What stands on one side of a block, as an insertion there names it. */
type ControlSide =
  | { type: "paragraph"; blockId: string }
  | { type: "table"; blockId: string }
  | { type: "listStart"; listStart: ListStartPlace }
  | { type: "none" };

/**
 * An operation on the filler of a block the source leaves empty, restated
 * beside the block: the paragraph or table it inserts goes in the gap before
 * or after the block, named by the paragraph or table on that side of it,
 * or, before a block that starts its list, by the start of that list; the
 * block stays as the source wrote it. Inside a table cell a paragraph goes
 * beside the block in that cell, as beside any paragraph of a cell, unless it
 * asks for `tablePlacement: "besideTable"`; a table goes beside the outermost
 * table. A paragraph kept in a cell has no name beside a nested table. The
 * filler's properties are none, so an inserted paragraph inherits none.
 * Every other operation would edit the filler, which holds nothing to edit.
 */
const besideEmptyControl = ({
  operation,
  control,
  projection,
}: BesideEmptyControlOptions): BesideEmptyControl => {
  const { doc } = projection;
  const tableAddress = (before: number) => {
    const table = doc.nodeAt(before);
    return table === null
      ? undefined
      : tableBlockAddress(projection, { table, tableStart: before + 1 });
  };
  const outer = findOutermostTableBoundary(doc, control.before);
  const sideOf = (side: "before" | "after"): ControlSide => {
    const $gap = doc.resolve(control[side]);
    const beside = blockBeside($gap, side);
    if (beside?.node.type.name === "paragraph") {
      const paragraph = projection.paragraphStartingAt(beside.position);
      return paragraph === undefined
        ? { type: "none" }
        : { type: "paragraph", blockId: paragraph.blockId };
    }
    if (beside?.node.type.name === "table") {
      const blockId = tableAddress(beside.position);
      return blockId === undefined
        ? { type: "none" }
        : { type: "table", blockId };
    }
    // Nothing after a block that ends its container names that gap: the
    // container's start is the other end of it.
    if (beside !== null || side === "after") return { type: "none" };
    // The block starts its list: the list is named by a paragraph it holds,
    // and every list ends with one.
    let named: string | undefined;
    $gap.parent.forEach((child, offset) => {
      if (named !== undefined || child.type.name !== "paragraph") return;
      named = projection.paragraphStartingAt($gap.start() + offset)?.blockId;
    });
    return named === undefined
      ? { type: "none" }
      : {
          type: "listStart",
          listStart: { blockId: named, position: $gap.pos },
        };
  };
  const noNeighbour = {
    type: "refused",
    message: "An empty control needs a block on that side.",
  } as const;
  /** Beside the paragraph `blockId` names, or the table it addresses. */
  type Beside = {
    blockId: string;
    side: "before" | "after";
    by: "paragraph" | "table";
  };
  type Placement = {
    side: "before" | "after";
    beside: (at: Beside) => FolioDocumentOperation;
  };
  const inCell =
    outer !== null &&
    isBlockInsertion(operation) &&
    operation.tablePlacement !== "besideTable";
  // The insertion named by what stands on `side` of the control, put on the
  // side of it that faces the control.
  const placed = ({ side, beside }: Placement): BesideEmptyControl => {
    const facing = side === "after" ? "before" : "after";
    if (outer !== null && !inCell) {
      const blockId = tableAddress(outer.before);
      return blockId === undefined
        ? noNeighbour
        : {
            type: "beside",
            operation: beside({ blockId, side, by: "table" }),
          };
    }
    const standing = sideOf(side);
    switch (standing.type) {
      case "paragraph":
        return {
          type: "beside",
          operation: beside({
            blockId: standing.blockId,
            side: facing,
            by: "paragraph",
          }),
        };
      case "table":
        return inCell
          ? noNeighbour
          : {
              type: "beside",
              operation: beside({
                blockId: standing.blockId,
                side: facing,
                by: "table",
              }),
            };
      case "listStart":
        return {
          type: "listStart",
          operation: beside({
            blockId: standing.listStart.blockId,
            side,
            by: "paragraph",
          }),
          listStart: standing.listStart,
        };
      case "none":
        return noNeighbour;
      default: {
        const unreachable: never = standing;
        return unreachable;
      }
    }
  };
  switch (operation.type) {
    case "insertAfterBlock":
    case "insertBeforeBlock": {
      const { precondition: _precondition, ...rest } = operation;
      return placed({
        side: operation.type === "insertAfterBlock" ? "after" : "before",
        beside: ({ blockId, side, by }) => ({
          ...rest,
          type: side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
          blockId,
          inheritFormatting: false,
          ...(by === "table" && { tablePlacement: "besideTable" as const }),
        }),
      });
    }
    case "insertTable":
    case "insertSignatureTable": {
      const { precondition: _precondition, ...rest } = operation;
      return placed({
        side: operation.position ?? "after",
        beside: ({ blockId, side }) => ({ ...rest, blockId, position: side }),
      });
    }
    case "replaceInBlock":
    case "replaceRange":
    case "replaceBlock":
    case "splitBlock":
    case "formatRange":
    case "mergeBlockWithNext":
    case "commentOnRange":
    case "commentOnBlock":
    case "deleteBlock":
    case "setBlockParagraphProperties":
    case "deleteTable":
    case "insertTableRow":
    case "deleteTableRow":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "mergeTableCells":
    case "splitTableCell":
    case "deleteNote":
      return {
        type: "refused",
        message: "This empty content control paragraph is not in the document.",
      };
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

const canonicalPublicStory = (story: FolioDocumentOperationStory): OpStory => {
  if (story === "main") return story;
  switch (story.type) {
    case "header":
    case "footer":
      return { kind: story.type, rId: story.relationshipId };
    case "footnote":
    case "endnote":
      return { kind: story.type, id: story.noteId };
    default: {
      const unreachable: never = story;
      return panic(`Unknown public operation story ${unreachable}`);
    }
  }
};

const batchStatus = (
  batch: FolioDocumentOperationBatch,
  skippedCount: number,
) => {
  if (batch.dryRun) return "previewed" as const;
  if (batch.atomic && skippedCount > 0) return "rejected" as const;
  return "committed" as const;
};

const emptyControlRefusal: ResolutionRefusal = (reason, message, ground) =>
  Result.err(
    new CanonicalPublicOperationResolutionError({
      reason,
      message: message ?? `The operation was refused: ${reason}.`,
      detail: message,
      ...(ground === undefined ? {} : { ground }),
    }),
  );

const restatedBeside = (
  options: BesideEmptyControlOptions,
): Result<
  Pick<ResolveCanonicalPublicOperationOptions, "operation" | "listStart">,
  CanonicalPublicOperationResolutionError
> => {
  const beside = besideEmptyControl(options);
  switch (beside.type) {
    case "refused":
      return emptyControlRefusal(
        "unsupportedBlock",
        beside.message,
        INVALID_REQUEST,
      );
    case "beside":
      return Result.ok({ operation: beside.operation });
    case "listStart":
      return Result.ok({
        operation: beside.operation,
        listStart: beside.listStart,
      });
    default: {
      const unreachable: never = beside;
      return unreachable;
    }
  }
};

/** Handles address isolated journal groups; no second document or PM history is retained. */
export class CanonicalPublicOperations {
  private readonly options: CanonicalPublicOperationsOptions;
  private readonly handles: {
    handle: FolioDocumentOperationUndoHandle;
    /** The session version the batch's undo expects. */
    version: number;
    /** The session version the batch started from. */
    startVersion: number;
    story: OpStory;
  }[] = [];
  private nextHandle = 1;
  private readonly handleNamespace = crypto.randomUUID();

  constructor(options: CanonicalPublicOperationsOptions) {
    this.options = options;
  }

  apply(
    options: CanonicalPublicOperationOptions,
  ): FolioDocumentOperationResult {
    const { session } = this.options;
    const parsed = parseFolioDocumentOperationBatch(options.batch);
    if (options.restagesSuggestions === true && parsed.mode !== "suggested")
      panic("Only a suggested batch restages suggestions.");
    const lockAdmission =
      options.restagesSuggestions === true
        ? CANONICAL_ADMISSION.restage
        : session.lockAdmission;
    // A suggested operation never folds into a suggestion already pending,
    // here or in the host's other stories.
    const batch =
      parsed.mode !== "suggested" ||
      options.restagesSuggestions === true ||
      session.isComposing
        ? parsed
        : withDistinctSuggestionIds(
            parsed,
            new Set([
              ...pendingSuggestionIdsIn(readModel(session.document)),
              ...(options.pendingSuggestionIds ?? []),
            ]),
          );
    const publicStory = options.story ?? "main";
    const story = canonicalPublicStory(publicStory);
    const state = this.options.getState(story);
    const projected = session.projectStory(story);
    // Read once, at the first operation that reaches the check: a batch the
    // session refuses as a whole reads no document.
    let definedReferences:
      | {
          styles: ReturnType<typeof styleDefinitionLookup>;
          definitions: StyleDefinitions | undefined;
          numberingInstanceIds: ReadonlySet<number>;
        }
      | undefined;
    const references = () => {
      if (definedReferences !== undefined) return definedReferences;
      const model = readModel(session.document);
      definedReferences = {
        definitions: model.package.styles,
        styles: styleDefinitionLookup(
          createStyleResolver(model.package.styles),
        ),
        numberingInstanceIds: new Set(
          model.package.numbering?.nums.map(({ numId }) => numId) ?? [],
        ),
      };
      return definedReferences;
    };
    const headingStyles = createOperationHeadingStyles();
    const headingLookups = new WeakMap<
      StyleDefinitions,
      ReturnType<typeof styleDefinitionLookup>
    >();
    const headingLookup = (definitions: StyleDefinitions) => {
      const existing = headingLookups.get(definitions);
      if (existing !== undefined) return existing;
      const lookup = styleDefinitionLookup(createStyleResolver(definitions));
      headingLookups.set(definitions, lookup);
      return lookup;
    };
    const { revisionHistory } = this.options;
    let nextRevisionId =
      options.revisionStamp?.idSeed ?? revisionHistory?.next ?? 1;
    let batchLease = session.idLease;
    if (!session.isComposing && options.revisionStamp === undefined) {
      // The package's physical wrappers may be distinct ids that the
      // parser coalesced into one logical change, and its annotations may
      // be ones the reader did not keep.
      const document = readModel(session.document);
      const taken = sharedSpaceIds(document);
      for (const currentStory of documentStories(document)) {
        const currentProjection = session.projectStory(currentStory);
        if (currentProjection.isOk())
          forEachAnnotationIdInDoc(currentProjection.value.doc, (id) =>
            taken.add(id),
          );
      }
      for (const id of taken) nextRevisionId = Math.max(nextRevisionId, id + 1);
      // With little room left past the highest id, the batch draws its
      // revision ids from the lowest ones no record or annotation holds, as
      // a lease does, so a package holding the largest id still takes edits.
      if (
        batchLease === undefined &&
        MAX_REVISION_ID + 1 - nextRevisionId < REVISION_ID_WRAP_HEADROOM
      ) {
        // Only a wrap needs the full history. The cursor covers it otherwise.
        for (const id of revisionHistory?.ids ?? []) taken.add(id);
        batchLease = wrappedRevisionLease(taken);
      }
    }
    const resultOf = ({
      applied,
      skipped,
      refusals,
      undoHandle,
      nextRevisionId: finalRevisionId,
      disposition = "normal",
      normalizations = [],
    }: Parameters<CommitListedBatchOptions["buildResult"]>[0] & {
      normalizations?: readonly FolioAIEditNormalization[];
    }): FolioDocumentOperationResult => {
      const failures = new Map(skipped.map((item) => [item.id, item]));
      const ordered = batch.operations.flatMap(({ id }) => {
        const failure = failures.get(id);
        if (!failure) return [];
        const canonicalRefusal = refusals.get(id);
        return [canonicalRefusal ? { ...failure, canonicalRefusal } : failure];
      });
      return {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        paragraphs: [],
        status:
          disposition === "refused" && !batch.dryRun
            ? "rejected"
            : batchStatus(batch, ordered.length),
        applied,
        skipped: ordered,
        issues: getFolioDocumentOperationIssues(batch.operations, ordered),
        receipts: getFolioDocumentOperationReceiptsForStory({
          operations: batch.operations,
          applied,
          story: publicStory,
        }),
        undoHandle,
        nextRevisionId: finalRevisionId,
        ...(normalizations.length === 0
          ? {}
          : { normalizations: [...normalizations] }),
      };
    };
    if (!state || projected.isErr() || session.isComposing)
      return resultOf({
        applied: [],
        skipped: batch.operations.map(({ id }) => ({
          id,
          reason: "documentNotEditable",
        })),
        refusals: new Map(),
        undoHandle: null,
        nextRevisionId,
      });
    const snapshotProjection = projected.value;
    const snapshotDocument = readModel(session.document);
    const tracked = batch.mode !== "direct";
    const suggested = batch.mode === "suggested";
    const author = options.author ?? "AI";
    const date = options.revisionStamp?.date ?? new Date().toISOString();
    const operationStaging = session.beginVerifiedOperationStaging(
      canonicalOperationStagingAccess,
      lockAdmission,
    );
    const bodyOf = (read: Document) =>
      findStoryBody(read, story) ??
      panic("A committed public operation lost its story.");

    const executeListed = (
      listed: FolioDocumentOperationBatch,
      verifyStepFidelity: RunListedBatchOptions["verifyStepFidelity"],
    ) => {
      // One allowance for a whole run of the batch, new for each run: a run
      // that is discarded leaves the next one as finely cut as the first.
      const { diff } = wordDiffSessionFromOptions(options.wordDiff);
      const mintList = createBatchListMinter(() => readModel(session.document));
      const allocate = createEditorIntentIdAllocator({
        reservedBlockIds: session.reservedBlockIds,
      });
      return runListedBatch({
        batch: listed,
        story,
        session,
        snapshotDocument,
        snapshotProjection,
        snapshotAnchors: options.snapshot.anchors,
        suggestedSupportedTypes: CANONICAL_SUGGESTED_OPERATION_TYPES,
        checkUndefinedReference: (operation) => {
          const referenceSet = references();
          const headings =
            options.undefinedReferences === "keep"
              ? referenceSet.definitions
              : headingStyles(referenceSet.definitions, operation);
          return findUndefinedOperationReference({
            operation,
            numberingInstanceIds: referenceSet.numberingInstanceIds,
            styles:
              headings === undefined || headings === referenceSet.definitions
                ? referenceSet.styles
                : headingLookup(headings),
            undefinedReferences: options.undefinedReferences,
          });
        },
        ...(verifyStepFidelity === undefined ? {} : { verifyStepFidelity }),
        checkAuthorIssue: (operation) =>
          (batch.mode === "direct"
            ? undefined
            : trackedChangeAuthorIssue(author)) ??
          (operation.type === "commentOnBlock" ||
          operation.type === "commentOnRange"
            ? commentAuthorIssue(author)
            : undefined),
        restateBesideEmptyControl: (operation) =>
          this.restatedBesideEmptyControl({
            operation,
            snapshot: options.snapshot,
            projection: snapshotProjection,
          }),
        restateAtListStart: ({ operation, listBlockId, projection }) => {
          const control = emptyControlStartingList(projection, listBlockId);
          return control === undefined
            ? emptyControlRefusal("missingBlock")
            : restatedBeside({ operation, control, projection });
        },
        holdsParagraph,
        initialNextRevisionId: nextRevisionId,
        applyOne: ({
          originalOperation,
          translatedOperation,
          resolvedRange,
          resolvedColumnIndex,
          listStart,
          document,
          liveProjection,
          liveNoteReferences,
          liveReservedBlockIds,
          nextRevisionId: stepRevisionId,
          reuseStaging: stepReuseStaging,
        }): AppliedStepOutcome => {
          const compiled = this.resolveOperation({
            operation: translatedOperation,
            ...(listStart === undefined ? {} : { listStart }),
            options,
            state,
            story,
            diff,
            tracked,
            suggested,
            mintList,
            liveProjection,
            liveDocument: document,
            liveNoteReferences,
            liveReservedBlockIds,
            ...(resolvedRange === undefined ? {} : { resolvedRange }),
            ...(resolvedColumnIndex === undefined
              ? {}
              : { resolvedColumnIndex }),
          });
          if (compiled.isErr()) {
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: compiled.error.reason,
                ...(compiled.error.detail === undefined
                  ? {}
                  : { message: compiled.error.detail }),
              },
              ...(compiled.error.ground === undefined
                ? {}
                : { refusal: compiled.error.ground }),
            };
          }
          const resolvedOp: PreparedOperation = compiled.value;
          if (
            tracked &&
            batch.existingRevisions === "refuse-cross-author" &&
            translatedOperation.type !== "commentOnBlock" &&
            translatedOperation.type !== "commentOnRange" &&
            createExistingRevisionGuard({
              doc: liveProjection.doc,
              author,
            })(
              operationClaim({
                ...resolvedOp,
                projection: liveProjection,
                tracked,
              }),
            )
          ) {
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: "existingRevisionConflict",
                message: EXISTING_REVISION_CONFLICT_MESSAGE,
              },
            };
          }
          const authorIssue =
            (batch.mode === "direct"
              ? undefined
              : trackedChangeAuthorIssue(author)) ??
            (resolvedOp.type === "commented"
              ? commentAuthorIssue(author)
              : undefined);
          if (authorIssue !== undefined) {
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: "invalidResult",
                message: authorIssue,
              },
            };
          }

          const suggestionId = suggestionIdOf(batch.mode, translatedOperation);
          let intents = resolvedOp.intents;
          // An unpaired half runs without its move id (`executeMoves`).
          if (blockMoveId(translatedOperation) !== undefined)
            intents = intents.map((intent) =>
              intent.type === "insertParagraphs" ||
              intent.type === "deleteParagraphs"
                ? { ...intent, move: true as const }
                : intent,
            );
          if (
            resolvedOp.keepsSectionBreak === true &&
            translatedOperation.type === "deleteBlock"
          ) {
            intents = sectionEndDeletionAsItRuns({
              document,
              story,
              blockId: translatedOperation.blockId,
              tracked,
            });
          }
          if (
            translatedOperation.type === "deleteBlock" &&
            tracked &&
            translatedOperation.moveId === undefined &&
            resolvedOp.keepsTablesApart !== true
          ) {
            intents = takenOverBreakRetractionAsItRuns({
              document,
              story,
              blockId: translatedOperation.blockId,
              author,
              suggestionId,
              intents:
                resolvedOp.keepsSectionBreak === true
                  ? intents
                  : addedMarkBeforeTableAsItRuns({
                      document,
                      story,
                      blockId: translatedOperation.blockId,
                      author,
                      intents,
                    }),
            });
          }
          let mergeAlreadySatisfied = false;
          if (translatedOperation.type === "mergeBlockWithNext") {
            const joining = mergeIntentsAsItRuns({
              document,
              story,
              intents,
              mode: batch.mode,
            });
            if (!joining) {
              return {
                status: "skipped",
                skip: {
                  id: originalOperation.id,
                  reason:
                    joining === null ? "missingBlock" : "unsupportedBlock",
                  message:
                    joining === null
                      ? "The join paragraph is gone."
                      : "No paragraph follows the join.",
                },
              };
            }
            intents = joining.intents;
            mergeAlreadySatisfied =
              batch.mode === "tracked-changes" &&
              joining.separator === "omittedBeforeTable";
          }

          const headings =
            options.undefinedReferences === "keep"
              ? document.package.styles
              : headingStyles(document.package.styles, translatedOperation);
          const withHeadings =
            headings === undefined || headings === document.package.styles
              ? document
              : {
                  ...document,
                  package: { ...document.package, styles: headings },
                };
          const compiledIntents = compilePublicIntents({
            document: withHeadings,
            story,
            intents,
            allocate,
            reservedBlockIds: liveReservedBlockIds,
            idLease: batchLease,
            nextRevisionId: stepRevisionId,
            mode: batch.mode === "direct" ? "direct" : "tracked-changes",
            suggestionId,
            author,
            date,
            ...(withHeadings === document && stepReuseStaging
              ? { verifyBatch: operationStaging.applyBatch }
              : {}),
          });
          if (compiledIntents.isErr()) {
            const failure = compilerRefusalSkip(compiledIntents.error);
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: failure.reason,
                message: failure.message,
              },
              ...(failure.refusal === undefined
                ? {}
                : { refusal: failure.refusal }),
            };
          }

          let nextDocument = compiledIntents.value.document;
          const operationBatches: (readonly DocumentOp[])[] = [
            ...compiledIntents.value.batches,
          ];
          if (
            translatedOperation.type === "mergeBlockWithNext" &&
            tracked &&
            batch.existingRevisions === "refuse-cross-author" &&
            overwritesForeignMergeFormatting({
              before: document,
              after: nextDocument,
              story,
              ops: operationBatches.flat(),
              author,
            })
          ) {
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: "existingRevisionConflict",
                message: EXISTING_REVISION_CONFLICT_MESSAGE,
              },
            };
          }
          const stepVerifiedBatches: VerifiedOperation[] = [
            ...compiledIntents.value.verifiedBatches,
          ];
          let commentId: number | undefined;
          let pastCommentIds = 0;
          if (resolvedOp.type === "commented") {
            const { comment } = resolvedOp;
            const commentLease =
              session.idLease === undefined ? undefined : batchLease;
            const id = freshCommentId(nextDocument, commentLease);
            const proposedBy =
              suggestionId === undefined ? {} : { suggestionId };
            if (id.isErr()) {
              return {
                status: "skipped",
                skip: {
                  id: originalOperation.id,
                  reason: "unsupportedBlock",
                  message: id.error.message,
                },
                refusal: groundForDocumentOpRefusal(id.error.reason),
              };
            }
            const commentContent = canonicalCommentBody(
              nextDocument,
              comment.text,
              commentLease,
            );
            let anchor:
              | { kind: "point"; at: TextPosition }
              | { kind: "range"; from: TextPosition; to: TextPosition };
            if (comment.inserted === true) {
              const { firstAdded, lastAdded } = insertedCommentRange({
                before: document,
                after: nextDocument,
                story,
                ops: compiledIntents.value.batches.flat(),
              });
              anchor =
                firstAdded?.paraId === undefined ||
                lastAdded?.paraId === undefined
                  ? { kind: "point", at: comment.to }
                  : {
                      kind: "range",
                      from: { story, blockId: firstAdded.paraId, offset: 0 },
                      to: {
                        story,
                        blockId: lastAdded.paraId,
                        offset: paragraphLength(lastAdded),
                      },
                    };
            } else {
              const anchorIn = (current: Document) =>
                findCommentAnchorParagraph({
                  document: current,
                  story,
                  blockId: comment.from.blockId,
                });
              const beforeAnchor = anchorIn(document);
              const afterAnchor = anchorIn(nextDocument);
              if (beforeAnchor === undefined || afterAnchor === undefined) {
                return {
                  status: "skipped",
                  skip: {
                    id: originalOperation.id,
                    reason: "missingBlock",
                    message: "The comment anchor no longer exists.",
                  },
                  refusal: STALE,
                };
              }
              const changed =
                batch.mode === "direct"
                  ? undefined
                  : revisionSpan(
                      afterAnchor.content,
                      new Set(compiledIntents.value.revisions),
                    );
              const from =
                changed === undefined
                  ? comment.from
                  : {
                      story: comment.from.story,
                      blockId: comment.from.blockId,
                      offset: changed.from,
                    };
              const to =
                changed === undefined
                  ? {
                      ...comment.to,
                      offset:
                        comment.to.offset +
                        paragraphLength(afterAnchor) -
                        paragraphLength(beforeAnchor),
                    }
                  : {
                      story: comment.from.story,
                      blockId: comment.from.blockId,
                      offset: changed.to,
                    };
              anchor =
                to.offset === from.offset
                  ? { kind: "point", at: from }
                  : { kind: "range", from, to };
            }
            const commented = compileCanonicalComments({
              document: nextDocument,
              idLease: batchLease,
              ...(withHeadings === document && stepReuseStaging
                ? { verifyBatch: operationStaging.applyBatch }
                : {}),
              command: {
                type: "create",
                comment: {
                  id: id.value,
                  author,
                  date,
                  done: false,
                  content: commentContent,
                  ...proposedBy,
                },
                anchor,
              },
            });
            if (commented.isErr()) {
              return {
                status: "skipped",
                skip: {
                  id: originalOperation.id,
                  reason: "unsupportedBlock",
                  message: commented.error.message,
                },
                refusal: commented.error.ground,
              };
            }
            nextDocument = commented.value.document;
            operationBatches.push(commented.value.ops);
            stepVerifiedBatches.push(...commented.value.verifiedBatches);
            commentId = id.value;
            pastCommentIds = id.value + 1;
            // An anchor inside a pending insertion cuts its record in two and
            // names the pieces with ids of its own.
            if (batchLease === undefined)
              for (const op of commented.value.ops)
                for (const offered of ("newIds" in op
                  ? op.newIds?.revision
                  : undefined) ?? [])
                  if (packageHoldsRevisionId(nextDocument.package, offered))
                    pastCommentIds = Math.max(pastCommentIds, offered + 1);
          }

          if (
            operationBatches.every((ops) => ops.length === 0) &&
            !mergeAlreadySatisfied
          ) {
            return {
              status: "skipped",
              skip: { id: originalOperation.id, reason: "noopOperation" },
            };
          }
          const locked = lockViolationBetween({
            before: document,
            after: nextDocument,
            admission: lockAdmission,
          });
          if (locked !== null) {
            return {
              status: "skipped",
              skip: {
                id: originalOperation.id,
                reason: CONTENT_CONTROL_LOCK,
                message: `Refused: ${lockedControlMessage(locked)}`,
              },
            };
          }

          const flatOps = operationBatches.flat();
          const blockIds = paragraphsPutIn({
            before: bodyOf(document),
            after: bodyOf(nextDocument),
          });
          const deletedKey =
            translatedOperation.type === "deleteBlock"
              ? idKey(translatedOperation.blockId)
              : undefined;
          let paragraphIdentity: BatchAppliedIdentity | undefined =
            batch.mode === "direct"
              ? joinedParagraphsOf(translatedOperation, intents)
              : trackedJoinOf(deletedKey, compiledIntents.value.absorbed);
          if (
            batch.mode === "direct" &&
            translatedOperation.type === "deleteBlock" &&
            paragraphIdentity === undefined &&
            locateParagraphThroughTextBoxes(
              nextDocument,
              story,
              translatedOperation.blockId,
            ) !== undefined
          ) {
            paragraphIdentity = {
              type: "retained",
              blockId: translatedOperation.blockId,
            };
          }

          const stylesChanged = withHeadings !== document;
          const stepBatches = !stylesChanged
            ? operationBatches
            : [
                [
                  packageResourcesOpOf({
                    before: document,
                    after: withHeadings,
                  }),
                ],
                ...operationBatches,
              ];
          const retiredCommentIds =
            batch.mode === "direct"
              ? []
              : [
                  ...new Set([
                    ...commentsRetiredBetween(document, nextDocument),
                    ...(resolvedOp.retireCommentIds ?? []),
                  ]),
                ];
          const revisionIds = [
            ...compiledIntents.value.revisions,
            ...compiledIntents.value.folded,
          ];
          const revisionId = primaryRevisionId({
            operation: translatedOperation,
            intents,
            document: nextDocument,
            revisionIds,
          });
          const stepMayAffectListRendering = (): boolean => {
            if (nextDocument.package.numbering === undefined) return false;
            if (
              nextDocument.package.numbering !== document.package.numbering ||
              nextDocument.package.styles !== document.package.styles
            ) {
              return true;
            }
            const hasParagraphListOrStyle = (blockId: string): boolean => {
              const p = liveProjection.paragraph(blockId);
              if (p === undefined) return false;
              const attrs = p.node.attrs;
              return (
                (attrs["listNumId"] !== null &&
                  attrs["listNumId"] !== undefined) ||
                (attrs["styleId"] !== null && attrs["styleId"] !== undefined)
              );
            };
            for (const op of flatOps) {
              switch (op.type) {
                case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
                case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
                case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
                  return true;
                case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
                  if ("numPr" in op.patch || "styleId" in op.patch) return true;
                  break;
                case DOCUMENT_OP_TYPES.INSERT_BLOCKS:
                  if (
                    op.blocks.some(
                      (b) =>
                        b.formatting?.numPr !== undefined ||
                        b.formatting?.styleId !== undefined,
                    )
                  ) {
                    return true;
                  }
                  if (hasParagraphListOrStyle(op.at.blockId)) return true;
                  break;
                case DOCUMENT_OP_TYPES.DELETE_BLOCKS:
                  if (op.blockIds.some(hasParagraphListOrStyle)) return true;
                  break;
                case DOCUMENT_OP_TYPES.JOIN_BLOCKS:
                  if (
                    hasParagraphListOrStyle(op.blockId) ||
                    hasParagraphListOrStyle(op.nextBlockId)
                  ) {
                    return true;
                  }
                  break;
                case DOCUMENT_OP_TYPES.SPLIT_BLOCK:
                  if (hasParagraphListOrStyle(op.at.blockId)) return true;
                  break;
                case DOCUMENT_OP_TYPES.RESOLVE_REVISION:
                  return true;
                default:
                  break;
              }
            }
            return false;
          };
          const normalizedDraft = stepMayAffectListRendering()
            ? session.normalizeListDraft(nextDocument)
            : nextDocument;
          const listNormalized = normalizedDraft !== nextDocument;
          nextDocument = normalizedDraft;
          const stagedVerified =
            !listNormalized &&
            stepReuseStaging &&
            withHeadings === document &&
            stepVerifiedBatches.length === stepBatches.length &&
            operationStaging.append(stepVerifiedBatches);

          return {
            status: "applied",
            nextDocument,
            stepBatches,
            flatOps,
            blockIds,
            ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
            entry: {
              id: originalOperation.id,
              ...(commentId === undefined ? {} : { commentId }),
              ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
              ...(revisionId === undefined ? {} : { revisionId, revisionIds }),
              ...(suggestionId === undefined ? {} : { suggestionId }),
              ...(retiredCommentIds.length === 0 ? {} : { retiredCommentIds }),
              ...(blockIds.length === 0 ? {} : { blockIds }),
            },
            normalizations: resolvedOp.normalizations,
            ...(resolvedOp.deletionSpans === undefined
              ? {}
              : { deletionSpans: resolvedOp.deletionSpans }),
            nextRevisionId: Math.max(
              stepRevisionId,
              compiledIntents.value.nextRevisionId,
              pastCommentIds,
            ),
            stagedVerified,
            listNormalized,
          };
        },
      });
    };

    /**
     * Run the batch with `moves` as relocations. A move needs both its
     * halves: when one is skipped, the other is a plain insertion or
     * deletion, so the batch runs again without that move.
     */
    const executeMoves = (
      moves: ReadonlySet<string>,
      verifyStepFidelity?: RunListedBatchOptions["verifyStepFidelity"],
    ): ExecutedListedBatch => {
      const listed = {
        ...batch,
        operations: batch.operations.map((operation) => {
          const moveId = blockMoveId(operation);
          return moveId === undefined || moves.has(moveId)
            ? operation
            : withoutMove(operation);
        }),
      };
      const run = executeListed(
        { ...listed, operations: inRunningOrder(listed.operations) },
        verifyStepFidelity,
      );
      const appliedMoves = listed.operations.flatMap((operation) => {
        const moveId = blockMoveId(operation);
        return moveId !== undefined && run.appliedById.has(operation.id)
          ? [moveId]
          : [];
      });
      const whole = new Set(
        [...moves].filter(
          (moveId) => appliedMoves.filter((id) => id === moveId).length !== 1,
        ),
      );
      return whole.size === moves.size
        ? { listed, moves, run }
        : executeMoves(whole, verifyStepFidelity);
    };

    const commitRun = (
      { listed, moves, run }: ExecutedListedBatch,
      allowFidelityRetry: boolean,
    ): FolioDocumentOperationResult => {
      const runNormalizations = [
        ...run.normalizations,
        ...batch.operations.flatMap((operation): FolioAIEditNormalization[] => {
          const moveId = blockMoveId(operation);
          return moveId === undefined ||
            moves.has(moveId) ||
            !run.appliedById.has(operation.id)
            ? []
            : [{ id: operation.id, code: "unpairedMove", moveId }];
        }),
      ];
      return commitListedBatch({
        batch: listed,
        story,
        publicStory,
        session,
        state,
        snapshotDocument,
        snapshotProjection,
        snapshotRead: options.snapshot,
        lockAdmission,
        run,
        operationStaging,
        stagingRefusalReason,
        buildResult: (built) =>
          resultOf({ ...built, normalizations: runNormalizations }),
        publish: this.options.publish,
        registerUndoHandle: ({ startVersion, story: handleStory }) => {
          const handle = {
            type: "documentOperationUndo",
            id: `canonical-${this.handleNamespace}-${String(this.nextHandle++)}`,
          } as const;
          this.handles.push({
            handle,
            version: session.version,
            startVersion,
            story: handleStory,
          });
          const excess = this.handles.length - this.options.undoLimit;
          if (excess > 0) this.handles.splice(0, excess);
          return handle;
        },
        getState: this.options.getState,
        snapshotState: this.options.snapshotState,
        ...(allowFidelityRetry
          ? {
              retryWithPerStepFidelity: () =>
                commitRun(
                  executeMoves(
                    moves,
                    ({
                      beforeDocument,
                      beforeProjection,
                      afterDocument,
                      afterProjection,
                      operation,
                      entry,
                      deletionSpans,
                    }) => {
                      const verdict = verifyTrackedOperations({
                        story,
                        admission: lockAdmission,
                        before: {
                          document: beforeDocument,
                          projection: beforeProjection.doc,
                        },
                        after: {
                          document: afterDocument,
                          projection: afterProjection.doc,
                        },
                        applied: [entry],
                        operations: [operation],
                        ...(deletionSpans === undefined
                          ? {}
                          : {
                              sourceRanges: new Map([
                                [operation.id, deletionSpans],
                              ]),
                            }),
                      });
                      return verdict.type === "refused"
                        ? verdict.message
                        : null;
                    },
                  ),
                  false,
                ),
            }
          : {}),
      });
    };

    return commitRun(executeMoves(pairedMoveIds(batch)), true);
  }

  undo(
    handle: FolioDocumentOperationUndoHandle,
  ): FolioDocumentOperationUndoResult {
    const index = this.handles.findIndex(
      ({ handle: existing }) =>
        existing.id === handle.id && existing.type === handle.type,
    );
    if (index < 0)
      return {
        status: "rejected",
        undoHandle: handle,
        reason: "unknownHandle",
      };
    if (index !== this.handles.length - 1)
      return { status: "rejected", undoHandle: handle, reason: "notLatest" };
    const entry = this.handles.at(-1);
    const { session } = this.options;
    if (!entry || entry.version !== session.version)
      return {
        status: "rejected",
        undoHandle: handle,
        reason: "documentChanged",
      };
    const state = this.options.getState(entry.story);
    if (!state)
      return {
        status: "rejected",
        undoHandle: handle,
        reason: "storyUnavailable",
      };
    const prepared = session.prepareUndo(state, entry.story);
    if (prepared.isErr())
      return {
        status: "rejected",
        undoHandle: handle,
        reason: "inverseRefused",
        message: prepared.error.message,
      };
    if (!this.options.publish(prepared.value))
      return {
        status: "rejected",
        undoHandle: handle,
        reason: "documentNotEditable",
      };
    this.handles.pop();
    // Undo advances the version while exposing the preceding unchanged
    // journal group: the batch before stays undoable when nothing came between
    // it and the batch just undone.
    const previous = this.handles.at(-1);
    if (previous && previous.version === entry.startVersion)
      previous.version = session.version;
    return { status: "undone", undoHandle: handle };
  }

  /**
   * A whole paragraph removed as the editor removes a selection of it with
   * its paragraph mark: from its start to the start of the paragraph after
   * it, or, for the paragraph that ends its block list, from the end of the
   * paragraph before it, whose mark then ends the list. Tracked, the text and
   * the mark are marked deleted.
   */
  private resolveBlockDeletion({
    operation,
    noteReferences,
    paragraph,
    projection,
    projectionStory,
    doc,
    tracked,
    suggested,
    refusal,
  }: ResolveBlockDeletionOptions) {
    // A direct deletion leaves no text for a comment to cover, as the default
    // engine finds; a tracked one covers the deleted words.
    if (operation.comment !== undefined && !tracked)
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    // A pending deletion already takes it whole, mark and words, as one of
    // the joined paragraph a deletion of the paragraph it joins took.
    if (tracked && goesWholeOnAcceptance(paragraph.node))
      return refusal("noopOperation");
    const isMove = operation.moveId !== undefined;
    const end = paragraph.start + paragraph.node.content.size;
    const afterPosition = doc.resolve(positionAfter(paragraph, doc));
    const after = afterPosition.nodeAfter;
    const before = nodeBeforeBoundaries(doc.resolve(paragraph.start - 1));
    const neighbour = (node: PMNode | null) => {
      const id: unknown = node?.attrs["paraId"];
      return node?.type.name === "paragraph" && typeof id === "string"
        ? projection.paragraph(id)
        : undefined;
    };
    // Block-level range boundaries hold nothing: the paragraph past them is
    // the one after it, whose mark the block deletion joins it to.
    const following = nodePastBoundaries(afterPosition);
    const next = neighbour(following);
    // Ending its container, one a pending deletion took keeps its mark: its
    // words and the break before it go.
    if (
      tracked &&
      following === null &&
      wordsJoinedIntoNone({
        doc,
        paragraphPos: paragraph.start - 1,
        noteReferences,
      }) !== null
    )
      return refusal("noopOperation");
    /** A table a pending deletion takes whole. */
    const goes = (block: PMNode): boolean =>
      tracked &&
      block.type.name === "table" &&
      tableGoes(block, { mode: "accept" });
    // Tracked, the paragraphs right before it a pending deletion takes whole
    // go on acceptance: the block before them is the one before it.
    const opening =
      tracked && !suggested
        ? goneWholeBefore(doc, paragraph.start - 1).at(-1)
        : undefined;
    const joinStart =
      (opening === undefined
        ? undefined
        : projection.paragraph(opening)?.start) ?? paragraph.start;
    // Between two tables, the deletion takes the words and leaves the mark in
    // every mode: directly the paragraph stays, empty, and accepting the
    // tracked deletion keeps it, so the tables stay apart.
    const keepsTablesApart = standsBetweenTables({
      doc,
      before: joinStart - 1,
      after: afterPosition.pos,
      goes,
    });
    // A paragraph that ends a section right before a table or a content
    // control keeps its mark, and the break on it, when its words go.
    const follower = nodePastBoundaries(doc.resolve(end + 1));
    const endsSection = paragraph.node.attrs["_sectionProperties"] != null;
    const keepsSectionMark =
      !isMove &&
      endsSection &&
      follower !== null &&
      follower.type.name !== "paragraph" &&
      !goes(follower);
    // A table before it leaves it no paragraph before it to end the list in
    // its place.
    const previous = keepsTablesApart ? undefined : neighbour(before);
    // A tracked deletion's comment covers the deleted paragraph's words.
    const commentFrom = projection.addressAt(paragraph.start);
    const commentTo = projection.addressAt(end);
    if (commentFrom.isErr() || commentTo.isErr())
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    // Paragraphs already pending whole deletion are gone once this one is
    // accepted too.
    const standingBefore = tracked
      ? nodeBeforePendingDeletions(doc.resolve(paragraph.start - 1))
      : before;
    const previousStanding = keepsTablesApart
      ? undefined
      : neighbour(standingBefore);
    // Ending a section before a table or a content control, with a paragraph
    // before it, the paragraph keeps its mark and with it its section break,
    // as the direct deletion's join leaves it: tracked, the deletion takes
    // its words and the mark of the paragraph before, which accepting joins
    // into it, as it does for a container's final paragraph
    // (`sectionEndDeletionAsItRuns`).
    const joinsIntoSectionMark =
      keepsSectionMark &&
      previousStanding !== undefined &&
      previousStanding.node.attrs["_sectionProperties"] == null;
    // After a block, no paragraph can take that mark over: it keeps the mark
    // and loses its words, as deleting it directly does.
    const staysForSectionMark =
      keepsSectionMark &&
      standingBefore !== null &&
      standingBefore.type.name !== "paragraph";
    const resolved = (
      intents: readonly EditorIntent[],
    ): Result<PreparedOperation, CanonicalPublicOperationResolutionError> =>
      Result.ok({
        ...(operation.comment === undefined
          ? { type: "plain", operation }
          : {
              type: "commented",
              operation,
              comment: {
                text: operation.comment.text,
                from: commentFrom.value,
                to: commentTo.value,
              },
            }),
        intents,
        normalizations: [],
        from: paragraph.start,
        to: end,
        ...(joinsIntoSectionMark ? { keepsSectionBreak: true as const } : {}),
        ...(keepsTablesApart && !isMove
          ? { keepsTablesApart: true as const }
          : {}),
      });
    const wholeParagraph = () =>
      resolved([
        {
          type: "deleteParagraphs",
          story: projectionStory,
          blockIds: [paragraph.blockId],
        },
      ]);
    const textFrom = (from: TextPosition): EditorIntent => ({
      type: "replaceText",
      from,
      to: commentTo.value,
      text: "",
    });
    const wordsOnly = () =>
      paragraph.start === end
        ? refusal("noopOperation")
        : resolved([textFrom(commentFrom.value)]);
    // Before a table, a paragraph whose own mark is a pending insertion and
    // that holds words of the original keeps that mark: tracked, the deletion
    // takes its words only, and rejecting the insertion later runs them into
    // the table as it would have. A paragraph the insertion added whole goes
    // with it, as the block deletion takes it. Where the block deletion can
    // record the deletion beside that insertion, it does, as the batch runs
    // (`addedMarkBeforeTableAsItRuns`).
    const keepsAddedMark =
      !joinsIntoSectionMark &&
      after?.type.name === "table" &&
      isInsertedPPrMark(paragraph.node.attrs["pPrMark"]) &&
      holdsOriginalWords(paragraph.node);
    if (
      !isMove &&
      (keepsTablesApart || (tracked && (staysForSectionMark || keepsAddedMark)))
    )
      return wordsOnly();
    if (!tracked) {
      if (next !== undefined) return wholeParagraph();
      // Removed directly, a paragraph no paragraph follows loses its words
      // and then joins the paragraph before it, whose properties it keeps;
      // the joined paragraph is the one whose mark remains, this one, as
      // accepting the tracked deletion leaves it. With none before it, it
      // only loses its words.
      // Before a table or another block, first in its container or after a
      // paragraph or a block, it goes whole, as accepting its tracked
      // deletion removes it: what stands before it keeps its own mark, and
      // with it any section break. A section break of its own is resolved by
      // the join below, after a paragraph that ends no section; after one
      // that does, it goes with its mark, as accepting the tracked deletion
      // takes it.
      if (
        after !== null &&
        !joinsIntoSectionMark &&
        !keepsTablesApart &&
        (before === null ||
          !endsSection ||
          previousStanding?.node.attrs["_sectionProperties"] != null)
      )
        return wholeParagraph();
      // The note's automatic marker is protected text but can travel with
      // the paragraph join. Clearing it first would refuse the whole edit.
      const markerWithoutText =
        after === null &&
        previous !== undefined &&
        projectionStory !== OP_STORIES.MAIN &&
        (projectionStory.kind === "footnote" ||
          projectionStory.kind === "endnote") &&
        !paragraphHoldsContent(paragraph.source);
      const intents: EditorIntent[] = [];
      if (!markerWithoutText && paragraph.start !== end)
        intents.push(textFrom(commentFrom.value));
      // The paragraph before it takes over: before a table or a content
      // control the deleted paragraph's mark goes with it, and the one before
      // it keeps its identity (`directJoinSurvivor`), unless that mark ends a
      // section: it stays with its break, as accepting the tracked deletion
      // leaves it.
      if (previous !== undefined)
        intents.push({
          type: "joinParagraphs",
          story: projectionStory,
          blockId: previous.blockId,
          nextBlockId: paragraph.blockId,
          survivor: directJoinSurvivor({
            laterMarkRemains: after === null || endsSection,
          }),
        });
      return intents.length === 0
        ? refusal("noopOperation")
        : resolved(intents);
    }
    // Tracked, the block deletion records the paragraph's own mark, which a
    // text range cannot say, as it records a move's source. At a final join
    // destination it names the destination itself, which still supplies the
    // container's last mark; move-source marks belong to their paired move.
    const deletesFinalJoin =
      after === null &&
      !suggested &&
      previous?.source.pPrMark?.kind === "del" &&
      !isDeletedPPrMark(paragraph.node.attrs["pPrMark"]);
    if (
      !joinsIntoSectionMark &&
      (after !== null || next !== undefined || isMove || deletesFinalJoin)
    )
      return wholeParagraph();
    // Past tables a pending deletion takes whole stands the paragraph whose
    // break the block deletion retires, as one at a time once they are gone.
    if (
      after === null &&
      followsParagraphPastGoneTables({
        doc,
        position: joinStart - 1,
        goneAfter: opening !== undefined,
        goes,
      })
    )
      return wholeParagraph();
    if (previous !== undefined) {
      // Paragraphs a pending deletion already takes whole, words and mark,
      // stand between it and the break the deletion retires: that is the
      // break before them, as accepting them would leave it.
      const followsGoneParagraph =
        markGoesWhenAccepted(previous.node.attrs["pPrMark"]) &&
        !paragraphContentOf(previous.node, "accepted") &&
        neighbour(nodeBeforeBoundaries(doc.resolve(previous.start - 1))) !==
          undefined;
      const boundariesBefore =
        doc.resolve(paragraph.start - 1).nodeBefore !== before;
      // The block deletion retires that break and gives this paragraph the
      // words' properties, which a text range over the joined marks cannot,
      // and keeps any block-level boundaries standing before it intact.
      // Ending a section before a block, the paragraph keeps its own mark
      // and break, which the block deletion would take there: the range takes
      // the mark before it, past the boundaries between, which stay where
      // they stand while it is pending.
      if (followsGoneParagraph || (boundariesBefore && !joinsIntoSectionMark))
        return wholeParagraph();
      const from = projection.addressAt(
        previous.start + previous.node.content.size,
      );
      return from.isErr()
        ? refusal("unsupportedBlock", undefined, INVALID_REQUEST)
        : resolved([textFrom(from.value)]);
    }
    // After tables other deletions take whole, every row, with a paragraph
    // before them that has no pending mark or section break, the block
    // deletion retires that paragraph's break in a join that waits on those
    // deletions, as deleting it once they are accepted does.
    const pastPendingTables = neighbour(
      paragraphPastPendingTables(doc.resolve(paragraph.start - 1)),
    );
    if (
      after === null &&
      pastPendingTables !== undefined &&
      pastPendingTables.source.pPrMark === undefined &&
      pastPendingTables.source.sectionProperties === undefined
    )
      return wholeParagraph();
    // After a table, or as the only paragraph of its container, the
    // paragraph ends its block list for good: it keeps its mark and loses its
    // words, as a tracked deletion of the whole paragraph leaves it and as
    // deleting it directly does.
    return wordsOnly();
  }

  /**
   * An operation resolved against its story. One naming the filler of a
   * block the source leaves empty is first restated beside that block.
   */
  private restatedBesideEmptyControl({
    operation,
    snapshot,
    projection,
  }: {
    operation: FolioDocumentOperation;
    snapshot: CanonicalPublicOperationOptions["snapshot"];
    projection: CanonicalProjection;
  }): Result<
    Pick<ResolveCanonicalPublicOperationOptions, "operation" | "listStart">,
    CanonicalPublicOperationResolutionError
  > {
    const blockId =
      operation.type === "replaceRange" ||
      operation.type === "formatRange" ||
      operation.type === "commentOnRange"
        ? operation.range.blockId
        : operation.blockId;
    const anchor = Object.hasOwn(snapshot.anchors, blockId)
      ? snapshot.anchors[blockId]
      : undefined;
    if (anchor === undefined || projection.paragraph(blockId) !== undefined)
      return Result.ok({ operation });
    const { doc } = projection;
    const control = emptyControlOfFiller(doc, blockId);
    if (control === undefined) return Result.ok({ operation });
    const filler = doc.nodeAt(control.before + 1);
    const fillerHash =
      filler === null
        ? panic("An empty control holds its filler paragraph.")
        : blockContentHash(filler, editingBookmarksOf(doc));
    if (
      operation.precondition &&
      fillerHash !== operation.precondition.blockContentHash
    )
      return emptyControlRefusal("preconditionFailed");
    if (fillerHash !== anchor.contentHash)
      return emptyControlRefusal("changedBlock");
    return restatedBeside({ operation, control, projection });
  }

  private resolveOperation({
    operation,
    listStart,
    options,
    story,
    diff,
    tracked,
    suggested,
    mintList,
    liveProjection: projection,
    liveDocument,
    liveNoteReferences: noteReferences,
    liveReservedBlockIds,
    resolvedRange,
    resolvedColumnIndex,
  }: ResolveCanonicalPublicOperationOptions) {
    const refusal: ResolutionRefusal = (reason, message, ground) =>
      Result.err(
        new CanonicalPublicOperationResolutionError({
          reason,
          message: message ?? `The operation was refused: ${reason}.`,
          detail: message,
          ...(ground === undefined ? {} : { ground }),
        }),
      );
    const skipAlike = (reason: FolioAIEditSkipReason, message: string) =>
      Result.err(
        new CanonicalPublicOperationResolutionError({
          reason,
          message,
          detail: message,
        }),
      );
    const notInTable = () =>
      skipAlike("unsupportedBlock", "The block is not in a table.");
    switch (operation.type) {
      case "replaceInBlock":
      case "replaceRange":
      case "replaceBlock":
      case "splitBlock":
      case "formatRange":
      case "mergeBlockWithNext":
      case "commentOnRange":
      case "commentOnBlock":
      case "deleteBlock":
      case "setBlockParagraphProperties":
      case "insertAfterBlock":
      case "insertBeforeBlock":
      case "insertTable":
      case "insertSignatureTable":
      case "deleteTable":
      case "insertTableRow":
      case "deleteTableRow":
      case "insertTableColumn":
      case "deleteTableColumn":
      case "mergeTableCells":
      case "splitTableCell":
      case "deleteNote":
        break;
      default: {
        const unreachable: never = operation;
        return unreachable;
      }
    }
    const blockId =
      operation.type === "replaceRange" ||
      operation.type === "formatRange" ||
      operation.type === "commentOnRange"
        ? operation.range.blockId
        : operation.blockId;
    const { doc } = projection;
    const sourceDocument = liveDocument;
    const paragraph = projection.paragraph(blockId);
    if (!paragraph)
      return holdsParagraph(doc, blockId)
        ? refusal(
            "unsupportedBlock",
            "The session has no address in this paragraph.",
            INVALID_REQUEST,
          )
        : refusal("missingBlock");
    if (
      (operation.type === "insertTable" ||
        operation.type === "insertSignatureTable") &&
      !supportsTableInsertionMode(
        operation.type,
        options.batch.mode ?? "tracked-changes",
      )
    )
      return refusal("unsupportedMode");
    const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
      fieldResults: "text",
      noteReferences,
    });
    // A replacement that names a style the paragraph does not have restyles
    // it, as the legacy engine does, even when its words stay the same.
    const restyles =
      operation.type === "replaceBlock" &&
      operation.styleId !== undefined &&
      operation.styleId !== (paragraph.source.formatting?.styleId ?? null);
    // A paragraph whose break is pending removal takes the edits the default
    // engine takes there, and refuses what it refuses, for the same reason
    // (`pendingMarkEditRefusal`): a restyling replacement edits the
    // paragraph's properties as well, after its words. A block beside it is
    // placed by the join it is part of (`besidePendingJoin`).
    const pendingRefusal = [
      pendingMarkEditOf(operation.type),
      ...(restyles ? (["paragraphProperties"] as const) : []),
    ]
      .map((edit) =>
        pendingMarkEditRefusal({
          edit,
          doc,
          paragraphPos: paragraph.start - 1,
          paragraph: paragraph.node,
          cleanText: clean.text,
        }),
      )
      .find((refused) => refused !== undefined);
    if (pendingRefusal !== undefined)
      return Result.err(
        new CanonicalPublicOperationResolutionError({
          reason: pendingRefusal.reason,
          message:
            pendingRefusal.message ??
            `The operation was refused: ${pendingRefusal.reason}.`,
          detail: pendingRefusal.message,
          ...(pendingRefusal.canonicalRefusal === undefined
            ? {}
            : { ground: pendingRefusal.canonicalRefusal }),
        }),
      );
    // A paragraph put in the cell of a row or cell pending deletion goes with
    // it once that deletion is accepted, as text written there would
    // (`pendingDeletion`): the requested place does not survive acceptance.
    if (
      staysInAnchorCell({
        operation,
        doc: projection.doc,
        anchor: paragraph,
      }) &&
      inDeletedTablePart(projection.doc, paragraph.start - 1)
    )
      return refusal(
        "pendingDeletion",
        'The anchor\'s table row or cell is pending deletion, and a paragraph put in that cell goes with it once the deletion is accepted. Reject that deletion first, or put the paragraph beside the table with tablePlacement: "besideTable".',
      );
    if (isTableStructureOperation(operation))
      return resolveTableStructure({
        operation,
        paragraph,
        projection,
        story,
        refusal,
        paragraphOf: (id) => projection.paragraph(id),
        notInTable,
        skipAlike,
        template: options.tableTemplates?.get(operation.id),
        styles: () => createStyleEngine(sourceDocument.package.styles),
        ...(resolvedColumnIndex === undefined ? {} : { resolvedColumnIndex }),
      });
    const staysInCell = staysInAnchorCell({
      operation,
      doc: projection.doc,
      anchor: paragraph,
    });
    if (
      operation.type === "insertTable" ||
      operation.type === "insertSignatureTable"
    )
      return resolveTableInsertion({
        operation,
        ...(listStart === undefined ? {} : { listStart }),
        paragraph,
        projection,
        story,
        noteReferences,
        refusal,
        skipAlike,
        template: options.tableTemplates?.get(operation.id),
      });
    // Nothing stands before a list's start: no pending join reads the place.
    if (isBlockInsertion(operation) && listStart !== undefined)
      return resolveBlockInsertion({
        operation,
        listStart,
        paragraph,
        named: paragraph,
        formattingSource: paragraph,
        projection,
        document: sourceDocument,
        noteReferences,
        story,
        mintList,
        refusal,
        skipAlike,
        staysInCell,
      });
    if (isBlockInsertion(operation)) {
      // A paragraph put after one whose break a pending join removes goes
      // where `insertionAfterPendingBreak` puts it, and one put before a
      // paragraph goes before the join it is part of, in every mode: a
      // suggestion lands where the same tracked insertion does, so
      // accepting it leaves what the direct edit does. One put after a
      // paragraph going whole before a content control goes before it: that
      // paragraph's mark has no paragraph after it to run into.
      const placing = { paragraph, projection, noteReferences };
      const side =
        operation.type === "insertBeforeBlock" ||
        goesWholeBeforeControl(paragraph, projection)
          ? "before"
          : "after";
      const pastJoin =
        staysInCell ||
        findOutermostTableBoundary(projection.doc, paragraph.start - 1) === null
          ? pastWordlessJoin({ ...placing, side })
          : undefined;
      const insertion: BlockInsertion = {
        ...operation,
        type:
          pastJoin === undefined && side === "before"
            ? "insertBeforeBlock"
            : "insertAfterBlock",
      };
      let placed: BesidePendingJoin;
      if (pastJoin !== undefined)
        placed = {
          place: pastJoin,
          formattingSource: lenderPastInsertions(
            pastJoin,
            paragraph,
            projection,
          ),
        };
      else if (side === "after") placed = placeAfter(placing);
      else placed = besidePendingJoin({ ...placing, side });
      // A block the join would run into the words before it, or into a
      // table after it, waits for the join to be resolved.
      const gap =
        insertion.type === "insertAfterBlock"
          ? placed.place.start - 1 + placed.place.node.nodeSize
          : placed.place.start - 1;
      if (
        joinStopsAtTableAfter({
          insertedBlock: "paragraph",
          doc: projection.doc,
          paragraphPos: gap,
          noteReferences,
        })
      )
        return refusal(
          PENDING_JOIN_INSERTION_REFUSAL.reason,
          PENDING_JOIN_INSERTION_REFUSAL.message,
        );
      return resolveBlockInsertion({
        operation: insertion,
        paragraph: placed.place,
        named: paragraph,
        formattingSource: placed.formattingSource,
        projection,
        document: sourceDocument,
        noteReferences,
        story,
        mintList,
        refusal,
        skipAlike,
        staysInCell,
      });
    }
    if (operation.type === "setBlockParagraphProperties")
      return resolveParagraphProperties({
        operation,
        paragraph,
        projection,
        mintList,
        refusal,
      });
    if (operation.type === "deleteBlock")
      return this.resolveBlockDeletion({
        operation,
        noteReferences,
        paragraph,
        projection,
        projectionStory: story,
        doc,
        tracked,
        suggested,
        refusal,
      });
    let start = 0;
    let end = clean.text.length;
    let text = "";
    switch (operation.type) {
      case "replaceInBlock": {
        if (resolvedRange !== undefined) {
          start = resolvedRange.startOffset;
          end = resolvedRange.endOffset;
          text = operation.replace;
          break;
        }
        if (operation.find === "") return refusal("emptyOperation");
        start = clean.text.indexOf(operation.find);
        if (start < 0) return refusal("missingFind");
        if (clean.text.indexOf(operation.find, start + 1) >= 0)
          return refusal("ambiguousFind");
        end = start + operation.find.length;
        text = operation.replace;
        break;
      }
      case "deleteNote": {
        if (resolvedRange !== undefined) {
          start = resolvedRange.startOffset;
          end = resolvedRange.endOffset;
          break;
        }
        // The marker names a live reference as this block reads it: a
        // reference pending deletion reads as no marker at all.
        const named = clean.structuralBoundaries.filter(
          (boundary) =>
            boundary.type === "noteReference" &&
            clean.text.slice(
              boundary.offset,
              boundary.offset + boundary.length,
            ) === operation.marker,
        );
        const reference = named.at(0);
        if (reference === undefined) return refusal("missingFind");
        if (named.length > 1) return refusal("ambiguousFind");
        start = reference.offset;
        end = start + operation.marker.length;
        break;
      }
      case "commentOnBlock":
        if (resolvedRange !== undefined) {
          start = resolvedRange.startOffset;
          end = resolvedRange.endOffset;
        } else if (operation.quote !== undefined) {
          start = clean.text.indexOf(operation.quote);
          if (start < 0) return refusal("missingFind");
          if (clean.text.indexOf(operation.quote, start + 1) >= 0)
            return refusal("ambiguousFind");
          end = start + operation.quote.length;
        }
        break;
      case "replaceRange":
      case "formatRange":
      case "commentOnRange":
        if (resolvedRange !== undefined) {
          start = resolvedRange.startOffset;
          end = resolvedRange.endOffset;
        } else {
          start = operation.range.startOffset;
          end = operation.range.endOffset;
          if (
            hashFolioAIBlockText(clean.text.slice(start, end)) !==
            operation.range.selectedTextHash
          )
            return refusal("staleRange");
        }
        text = operation.type === "replaceRange" ? operation.replace : "";
        break;
      case "replaceBlock":
        text = operation.text;
        break;
      case "splitBlock":
        start = operation.offset;
        end = start + (operation.separator?.length ?? 0);
        if (
          start <= 0 ||
          start >= clean.text.length ||
          clean.text.slice(start, end) !== (operation.separator ?? "")
        )
          return refusal("staleRange");
        break;
      case "mergeBlockWithNext":
        // A tab or line feed in the separator is written as its element; a
        // carriage return names no element of its own.
        if (/\r/u.test(operation.separator ?? ""))
          return refusal(
            "unsupportedBlock",
            "A join separator cannot contain a carriage return.",
            INVALID_REQUEST,
          );
        start = clean.text.length;
        end = start;
        break;
      default: {
        const unreachable: never = operation;
        return unreachable;
      }
    }
    // An annotation only adds marks, so it may meet a letter's combining mark
    // or an emoji sequence's joiner; it never halves a surrogate pair. A text
    // change or a break keeps every grapheme cluster whole.
    const characterSplit = describeCharacterSplit(
      clean.text,
      [start, end],
      ANNOTATING_OPERATION_TYPES.has(operation.type) ? "codePoint" : "grapheme",
    );
    if (characterSplit !== null)
      return refusal("splitsCharacter", characterSplit);
    // A note reference is not text: a replacement rewrites the prose around
    // the references its range holds, each kept in place, as the shared
    // segmentation pairs them. A comment or formatting covers whole
    // references as it covers the words beside them, and leaves them in
    // place. A range that cuts a reference and a replacement that drops,
    // moves or invents a reference are refused.
    const replacesText =
      operation.type === "replaceInBlock" ||
      operation.type === "replaceRange" ||
      operation.type === "replaceBlock" ||
      operation.type === "deleteNote";
    const references = noteReferenceSpansWithin(clean, start, end);
    if (cutsIntoNoteReference(clean, start, end))
      return refusal("protectedReference");
    const range = resolveCleanTextRange({
      cleanBlock: clean,
      startOffset: start,
      endOffset: end,
    });
    // The text matched above and no reference is cut, so only structure
    // leaves the range unresolved: an edge inside a field result, which
    // names text no run holds, or a page-break run inside it. Both engines
    // skip it alike, with the reason alone, before reading what the
    // replacement writes.
    if (!range)
      return Result.err(
        new CanonicalPublicOperationResolutionError({
          reason: "unsupportedBlock",
          message: "The range crosses a field result or page-break run.",
          detail: undefined,
        }),
      );
    // Inline emphasis or dropped formatting rebuilds the replaced runs whole,
    // the references among them included.
    const dropsFormatting =
      operation.type === "replaceBlock" &&
      operation.preserveFormatting === false;
    const emphasis =
      replacesText && hasInlineEmphasis(text)
        ? parseInlineEmphasisRuns(text)
        : undefined;
    if (
      replacesText &&
      references.length > 0 &&
      (dropsFormatting || emphasis !== undefined)
    )
      return refusal("protectedReference");
    // The replacement writes the words its emphasis markers mark; directly,
    // as the default engine writes them, they are bold or italic, and a
    // replacement that drops the paragraph's formatting writes them with
    // none of their own in a paragraph that states none. A redline is text
    // only, as the default engine records it: it keeps the formatting and
    // writes the words plain.
    if (emphasis !== undefined) text = stripInlineEmphasisMarkers(text);
    const rebuilds = !tracked && dropsFormatting;
    const emphasized = tracked ? [] : emphasizedSpans(emphasis);
    const rewritesWhole = rebuilds || emphasized.length > 0;
    // Only a replacement rewrites the prose between references.
    const kept = segmentsAroundNoteReferences(
      clean.text.slice(start, end),
      replacesText ? text : clean.text.slice(start, end),
      references,
    );
    // A comparison also removes references and writes new ones as their
    // markers (turned back into references once the batch lands): its
    // replacement is one piece, and a change touching a reference takes the
    // whole reference. A note deletion takes exactly its reference.
    const editsReferences =
      operation.type === "deleteNote" ||
      (kept === null && replacesText && noteReferenceEditsAllowed());
    const segments = editsReferences
      ? {
          source: [{ offset: 0, text: clean.text.slice(start, end) }],
          replacement: [text],
        }
      : kept;
    if (segments === null) return refusal("protectedReference");
    const prose = replacesText ? segments.replacement.join("") : "";
    // A marker-shaped string the replacement writes of its own would read
    // as a reference the document does not hold; only a comparison turns
    // markers into references.
    if (!editsReferences && /\[\^(?:e)?\d+\]/u.test(prose))
      return refusal(
        "protectedReference",
        "A replacement writes no note marker of its own.",
      );
    // A tab or line feed is written as its element; a carriage return names
    // no element of its own.
    if (/\r/u.test(prose))
      return refusal(
        "unsupportedBlock",
        "Canonical public replacements require plain text.",
        INVALID_REQUEST,
      );
    const from = projection.addressAt(range.from);
    const to = projection.addressAt(range.to);
    if (from.isErr() || to.isErr())
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    const resolvedComment = resolveComment({
      operation,
      from: from.value,
      to: to.value,
    });
    if (
      operation.type === "commentOnBlock" ||
      operation.type === "commentOnRange"
    ) {
      // A proposed comment is shown, listed and resolved by the words it
      // covers; one over no shown words (a paragraph whose text is empty or
      // all deleted) would stage a suggestion no reviewer can see, as
      // accepting the deletion of a proposed comment's words retires it.
      if (options.batch.mode === "suggested" && start === end)
        return refusal(
          "emptyOperation",
          "A comment needs paragraph text to cover.",
        );
      return Result.ok({
        ...resolvedComment,
        intents: [],
        normalizations: [],
        from: range.from,
        to: range.to,
      });
    }
    const restyle =
      restyles &&
      operation.type === "replaceBlock" &&
      operation.styleId !== undefined
        ? statedPropertiesIntents({
            story,
            blockId: paragraph.blockId,
            properties: { styleId: operation.styleId },
            mintList,
          })
        : [];
    if (
      resolvedComment.type === "plain" &&
      operation.type !== "splitBlock" &&
      operation.type !== "formatRange" &&
      operation.type !== "mergeBlockWithNext" &&
      restyle.length === 0 &&
      !rewritesWhole &&
      clean.text.slice(start, end) === text
    )
      return refusal("noopOperation");
    let intent: EditorIntent;
    switch (operation.type) {
      case "splitBlock": {
        const allocated = createEditorIntentIdAllocator({
          reservedBlockIds: liveReservedBlockIds,
        })(
          sourceDocument,
          { type: "splitParagraph", at: from.value, to: to.value },
          this.options.session.idLease,
        );
        if (allocated.isErr())
          return refusal(
            "missingBlock",
            allocated.error.message,
            groundForDocumentOpRefusal(allocated.error.reason),
          );
        // The first half keeps the paragraph's identity, as the default
        // engine's split does.
        intent = {
          type: "splitParagraph",
          at: from.value,
          to: to.value,
          newHalf: "second",
          newBlockId: allocated.value.newBlockId,
        };
        break;
      }
      case "mergeBlockWithNext": {
        const next = projection.nextParagraphInContainer(blockId);
        // The block exists; it ends its container, so there is nothing to
        // merge it with.
        if (next === undefined)
          return skipAlike(
            "unsupportedBlock",
            "No paragraph follows the container's last block.",
          );
        // The merged paragraph is the one whose mark remains, the second,
        // as accepting the tracked merge leaves it.
        intent = {
          type: "joinParagraphs",
          story,
          blockId,
          nextBlockId: next.blockId,
          survivor: directJoinSurvivor(),
        };
        break;
      }
      case "formatRange": {
        const formatting = operation.formatting;
        const patch = {
          ...(formatting.bold === undefined ? {} : { bold: formatting.bold }),
          ...(formatting.italic === undefined
            ? {}
            : { italic: formatting.italic }),
          ...(formatting.underline === undefined
            ? {}
            : {
                underline:
                  formatting.underline === null
                    ? null
                    : { style: formatting.underline ? "single" : "none" },
              }),
          ...(formatting.strike === undefined
            ? {}
            : { strike: formatting.strike, doubleStrike: null }),
          ...(formatting.fontSizePt === undefined
            ? {}
            : {
                fontSize:
                  formatting.fontSizePt === null
                    ? null
                    : formatting.fontSizePt * 2,
              }),
          ...(formatting.fontFamily === undefined
            ? {}
            : {
                fontFamily:
                  formatting.fontFamily === null
                    ? null
                    : {
                        ascii: formatting.fontFamily,
                        hAnsi: formatting.fontFamily,
                      },
              }),
          ...(formatting.highlight === undefined
            ? {}
            : { highlight: formatting.highlight }),
          ...(formatting.color === undefined
            ? {}
            : {
                color:
                  formatting.color === null
                    ? null
                    : {
                        rgb: formatting.color.replace(/^#/u, "").toUpperCase(),
                      },
              }),
        } as const satisfies RunPropsPatch;
        intent = { type: "formatRun", from: from.value, to: to.value, patch };
        break;
      }
      case "deleteNote":
        intent = {
          type: "replaceText",
          from: from.value,
          to: to.value,
          text: "",
        };
        break;
      case "replaceInBlock":
      case "replaceRange":
      case "replaceBlock":
        intent = {
          type: "replaceText",
          from: from.value,
          to: to.value,
          text,
          ...(options.replacementBackground === "keep"
            ? {}
            : { runPropsPatch: { highlight: null, shading: null } }),
        };
        break;
      default: {
        const unreachable: never = operation;
        return panic(`Unknown canonical public operation ${unreachable}`);
      }
    }
    const intents: EditorIntent[] = [];
    const normalizations: FolioAIEditNormalization[] = [];
    let deletionSpans: PreparedOperation["deletionSpans"];
    let blockRetirement: ReturnType<typeof rangeCommentsAnchoredInBlock>;
    if (intent.type === "replaceText") {
      // The shared plan, as the default engine writes it: the direct edit
      // writes the smallest change, a redline cuts its changes for the reader
      // and keeps every field the direct edit keeps. Each piece of prose
      // between kept references changes on its own, so no change reaches a
      // reference; one that edits references takes each it touches whole.
      const replacementSource = {
        source: clean.text.slice(start, end),
        replacement: text,
        noteReferences: references,
        editsReferences,
        fields: clean.structuralBoundaries.flatMap((boundary) =>
          boundary.type === "field"
            ? [{ offset: boundary.offset - start, length: boundary.length }]
            : [],
        ),
      };
      // Emphasis and dropped formatting rewrite the whole match, so the
      // words they write stand together where it stood, as the default
      // engine rebuilds them.
      let planChanges: (
        source: string,
        target: string,
      ) => readonly { start: number; end: number; text: string }[] =
        planTextChanges;
      if (tracked)
        planChanges = (source, target) =>
          changesFromSegments(diff(source, target));
      if (rewritesWhole) planChanges = rewriteWhole;
      let planned = planReplacementChanges({
        ...replacementSource,
        planChanges,
        ...(tracked ? { keepFieldsOf: planTextChanges } : {}),
      });
      // A comment goes with exactly the words the edit takes, so its fate
      // must not depend on the mode: accepting the tracked edit equals making
      // it directly. A word diff can strike unchanged text at a comment edge
      // and reinsert it outside the range, keep a word the direct cuts take,
      // or align a repeated word to its other occurrence, so that new text
      // lands inside a comment the direct edit writes beside, or the other
      // way round ("done" to "done done" inserts after "done" directly and
      // before it in a word diff). Where either plan changes words under a
      // comment or writes text inside or at the edge of one, the tracked edit
      // takes the direct cuts.
      const commentedAt = (index: number) => {
        const position = clean.offsets[index];
        return (
          position !== undefined &&
          paragraph.node
            .nodeAt(position - paragraph.start)
            ?.marks.some((mark) => mark.type.name === "comment") === true
        );
      };
      // A gap between two characters a comment covers, or at its edge.
      const commentTouchesGap = (gap: number) =>
        commentedAt(gap - 1) || commentedAt(gap);
      const touchesComment = (
        changes: readonly { start: number; end: number; text: string }[] | null,
      ) =>
        changes?.some((change) => {
          const changeStart = start + change.start;
          const changeEnd = start + change.end;
          for (let index = changeStart; index < changeEnd; index++)
            if (commentedAt(index)) return true;
          return (
            change.text.length > 0 &&
            (commentTouchesGap(changeStart) || commentTouchesGap(changeEnd))
          );
        }) === true;
      if (tracked && touchesComment([{ start: 0, end: end - start, text }])) {
        const directCuts = planReplacementChanges({
          ...replacementSource,
          planChanges: planTextChanges,
        });
        if (touchesComment(planned) || touchesComment(directCuts))
          planned = directCuts;
      }
      // The segments above keep the references, or the replacement edits
      // them, so a plan always exists and reproduces the replacement.
      if (planned === null)
        return panic("Planned changes must reproduce the replacement.");
      const wholeSourceChange = (() => {
        if (planned.length !== 1) return false;
        const onlyChange = planned.at(0);
        if (onlyChange === undefined) return false;
        const { start: changeStart, end: changeEnd } = onlyChange;
        return (
          changeStart === 0 && changeEnd === replacementSource.source.length
        );
      })();
      if (operation.type === "replaceBlock" && wholeSourceChange)
        blockRetirement = rangeCommentsAnchoredInBlock(
          sourceDocument,
          doc,
          story,
          operation.blockId,
        );
      // Keep repeated tabs and breaks in place. A replacement that changes
      // the separators passes them to the editor as inline elements. One
      // retiring comments takes the block whole in one change, so it takes
      // every reference mark it names.
      const separated =
        blockRetirement === undefined
          ? cutAroundRepeatedSeparators(replacementSource.source, planned)
          : planned;
      const changes = separated.map((change) => ({
        start: start + change.start,
        end: start + change.end,
        text: change.text,
      }));
      const textBoxAnchors: { from: number; to: number }[] = [];
      paragraph.node.descendants((node, pos) => {
        if (node.type.name === "textBoxAnchor") {
          const anchorFrom = paragraph.start + pos;
          textBoxAnchors.push({
            from: anchorFrom,
            to: anchorFrom + node.nodeSize,
          });
          return false;
        }
        return true;
      });
      const placePiece = (
        change: { start: number; end: number; text: string },
        bounds?: { minFrom?: number; maxTo?: number },
      ) => {
        const gap = resolveCleanTextRange({
          cleanBlock: clean,
          startOffset: change.start,
          endOffset: change.end,
        });
        if (!gap) return undefined;
        // Keep trailing references and struck text outside the replacement;
        // a reference the change ends with goes with it whole.
        const lastCharacter =
          change.end > change.start &&
          !endsWithNoteReference(clean, change.start, change.end)
            ? clean.offsets[change.end - 1]
            : undefined;
        // A character an element reads as, such as a field's result, ends
        // where the element does.
        const lastHolder =
          lastCharacter === undefined
            ? null
            : paragraph.node.nodeAt(lastCharacter - paragraph.start);
        const afterLast =
          lastCharacter === undefined
            ? undefined
            : lastCharacter +
              (lastHolder === null || lastHolder.isText
                ? 1
                : lastHolder.nodeSize);
        const pieceFrom =
          bounds?.minFrom === undefined
            ? gap.from
            : Math.max(gap.from, bounds.minFrom);
        const rawTo =
          afterLast === undefined
            ? gap.to
            : Math.max(pieceFrom, Math.min(gap.to, afterLast));
        const pieceTo =
          bounds?.maxTo === undefined
            ? rawTo
            : Math.max(pieceFrom, Math.min(rawTo, bounds.maxTo));
        return { ...change, from: pieceFrom, to: pieceTo };
      };
      const placeChanges = (
        pieces: readonly { start: number; end: number; text: string }[],
      ) => {
        const placed = [];
        for (const change of pieces) {
          const whole = placePiece(change);
          if (whole === undefined) return undefined;
          const crossed =
            whole.from < whole.to
              ? textBoxAnchors.filter(
                  (boxAnchor) =>
                    boxAnchor.from < whole.to && boxAnchor.to > whole.from,
                )
              : [];
          if (crossed.length === 0) {
            placed.push(whole);
            continue;
          }
          // Keep text-box anchors intact when a replacement spans across them
          // (for example after merging a host paragraph with the next block).
          let cursorStart = change.start;
          let minFrom: number | undefined;
          let remainingText = change.text;
          for (const boxAnchor of crossed) {
            let splitOffset = cursorStart;
            while (
              splitOffset < change.end &&
              (clean.offsets[splitOffset] ?? whole.to) < boxAnchor.to
            ) {
              splitOffset += 1;
            }
            if (splitOffset > cursorStart) {
              const before = placePiece(
                { start: cursorStart, end: splitOffset, text: remainingText },
                {
                  ...(minFrom === undefined ? {} : { minFrom }),
                  maxTo: boxAnchor.from,
                },
              );
              if (before === undefined) return undefined;
              placed.push(before);
              remainingText = "";
            }
            cursorStart = splitOffset;
            minFrom = boxAnchor.to;
          }
          if (cursorStart < change.end || remainingText.length > 0) {
            const after = placePiece(
              { start: cursorStart, end: change.end, text: remainingText },
              minFrom === undefined ? undefined : { minFrom },
            );
            if (after === undefined) return undefined;
            placed.push(after);
          }
        }
        return placed;
      };
      const addressable = (
        placed: readonly { from: number; to: number }[],
      ): boolean =>
        placed.every(
          ({ from: changeFrom, to: changeTo }) =>
            projection
              .addressAt(
                changeFrom,
                changeFrom < changeTo ? "afterMarkers" : undefined,
              )
              .isOk() &&
            projection
              .addressAt(
                changeTo,
                changeFrom < changeTo ? "beforeMarkers" : undefined,
              )
              .isOk(),
        );
      let replacementChanges = placeChanges(changes);
      if (replacementChanges === undefined)
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      // A change the word diff places inside an element edited only whole,
      // such as a field whose result is in more than one format, replaces
      // each piece of prose whole instead: the replaced text holds the
      // element entirely, or the replacement is refused as cutting into it.
      if (!addressable(replacementChanges)) {
        const whole = placeChanges(
          segments.source.flatMap((piece, index) => {
            const replacement = segments.replacement[index] ?? "";
            if (replacement === piece.text) return [];
            const pieceStart = start + piece.offset;
            return [
              {
                start: pieceStart,
                end: pieceStart + piece.text.length,
                text: replacement,
              },
            ];
          }),
        );
        if (whole === undefined)
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        replacementChanges = whole;
      }
      // A block replacement retires comments only as one change taking the
      // block whole; one placed in pieces names none, and each piece that
      // takes a reference mark retires its comment.
      if (replacementChanges.length !== 1) blockRetirement = undefined;
      if (tracked && !suggested)
        deletionSpans = replacementChanges.filter(
          (span) => span.from < span.to,
        );
      // The background goes from every stretch a change touches, its kept
      // characters included, as the default engine clears it: changing one
      // digit of a highlighted amount fills the whole amount. The kept
      // characters are formatted first, while the source offsets still name
      // them; the replacements write their own text without it.
      if (intent.runPropsPatch !== undefined) {
        const nodeAtCharacter = (index: number) => {
          const position = clean.offsets[start + index];
          return position === undefined
            ? null
            : paragraph.node.nodeAt(position - paragraph.start);
        };
        const local = replacementChanges.map((change) => ({
          start: change.start - start,
          end: change.end - start,
          text: change.text,
        }));
        const keptTouched = [
          ...touchedBackgroundStretches(local, {
            length: end - start,
            hasBackground: (index) =>
              nodeAtCharacter(index)?.marks.some((mark) =>
                BACKGROUND_MARK_NAMES.has(mark.type.name),
              ) ?? false,
          }),
        ]
          .filter((index) =>
            local.every(
              (change) => index < change.start || index >= change.end,
            ),
          )
          .toSorted((left, right) => left - right);
        if (
          tracked &&
          keptTouched.some((index) =>
            nodeAtCharacter(index)?.marks.some(
              (mark) =>
                mark.type.name === "runPropertyChange" &&
                expectRunPropertyChangeMarkAttrs(mark).changes.length > 0,
            ),
          )
        )
          return refusal("pendingRunPropertyChange");
        const stretches: { start: number; end: number }[] = [];
        for (const index of keptTouched) {
          const last = stretches.at(-1);
          if (last !== undefined && last.end === index) last.end = index + 1;
          else stretches.push({ start: index, end: index + 1 });
        }
        for (const stretch of stretches) {
          const cleared = resolveCleanTextRange({
            cleanBlock: clean,
            startOffset: start + stretch.start,
            endOffset: start + stretch.end,
          });
          const clearedFrom =
            cleared && projection.addressAt(cleared.from, "afterMarkers");
          const clearedTo =
            cleared && projection.addressAt(cleared.to, "beforeMarkers");
          if (
            !clearedFrom ||
            !clearedTo ||
            clearedFrom.isErr() ||
            clearedTo.isErr()
          )
            return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
          intents.push({
            type: "formatRun",
            from: clearedFrom.value,
            to: clearedTo.value,
            patch: intent.runPropsPatch,
          });
        }
      }
      const directPlan = tracked
        ? planReplacementChanges({
            ...replacementSource,
            planChanges: planTextChanges,
          })
        : null;
      const directChanges =
        directPlan === null
          ? undefined
          : placeChanges(
              cutAroundRepeatedSeparators(
                replacementSource.source,
                directPlan,
              ).map(
                ({ start: localStart, end: localEnd, text: replacement }) => ({
                  start: start + localStart,
                  end: start + localEnd,
                  text: replacement,
                }),
              ),
            );
      const addressedDirectChanges =
        directChanges !== undefined && addressable(directChanges)
          ? directChanges
          : undefined;
      const formattingSources =
        addressedDirectChanges === undefined
          ? undefined
          : replacementRunSources({
              paragraph: paragraph.node,
              paragraphStart: paragraph.start,
              offsets: clean.offsets,
              start,
              end,
              direct: addressedDirectChanges,
              tracked: replacementChanges,
              projection,
            });
      for (const change of addressedDirectChanges ?? replacementChanges) {
        const gap = { from: change.from, to: change.to };
        if (change.text.length > 0 && gap.from < gap.to) {
          let first: readonly Mark[] | null = null;
          let uniform = true;
          paragraph.node.nodesBetween(
            gap.from - paragraph.start,
            gap.to - paragraph.start,
            (node) => {
              if (
                !node.isText ||
                node.marks.some((mark) => mark.type.name === "deletion")
              )
                return;
              const marks = node.marks.filter(
                (mark) => mark.type.name !== "insertion",
              );
              if (first === null) first = marks;
              else if (!Mark.sameSet(first, marks)) uniform = false;
            },
          );
          if (!uniform && normalizations.length === 0)
            normalizations.push({
              id: operation.id,
              code: "uniformReplacementFormatting",
            });
        }
      }
      // Where the words the replacement writes begin: its first change's
      // start, which no later change moves.
      let wordsStart: TextPosition | undefined;
      for (const [index, change] of [
        ...replacementChanges.entries(),
      ].reverse()) {
        let gap = { from: change.from, to: change.to };
        const sources = formattingSources?.[index];
        // The direct diff writes new text at the first removed character.
        // When that character is inside a control, delete the tail outside
        // it first so the replacement can continue the original control.
        if (
          !tracked &&
          blockRetirement === undefined &&
          change.text !== "" &&
          gap.from < gap.to
        ) {
          const sourceHolder = projection.doc.resolve(gap.from);
          if (
            sourceHolder.parent.type.name === "sdt" &&
            gap.to > sourceHolder.after()
          ) {
            const tailStart = sourceHolder.after();
            const tailFrom = projection.addressAt(tailStart, "afterMarkers");
            const tailTo = projection.addressAt(gap.to, "beforeMarkers");
            if (tailFrom.isErr() || tailTo.isErr())
              return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
            intents.push({
              type: "replaceText",
              from: tailFrom.value,
              to: tailTo.value,
              text: "",
              inside: controlEdgesAt(projection.doc, tailStart, gap.to),
            });
            gap = { from: gap.from, to: sourceHolder.end() };
          }
        }
        // A partial replacement stays inside the markers beside it. A block
        // replacement whose single change takes the paragraph whole reaches
        // around those markers, so accepting its tracked form empties the
        // same ranges the direct form retires. An insertion takes the caret's
        // gap.
        const replacementEdges =
          blockRetirement === undefined
            ? ({ start: "afterMarkers", end: "beforeMarkers" } as const)
            : ({ start: "beforeMarkers", end: "afterMarkers" } as const);
        const edges = gap.from < gap.to ? replacementEdges : undefined;
        const caret =
          edges === undefined && blockRetirement === undefined
            ? projection.acceptedCaretAt(gap.from)
            : undefined;
        const changeFrom =
          caret ??
          (blockRetirement === undefined
            ? projection.addressAt(gap.from, edges?.start)
            : Result.ok(blockRetirement.from));
        const changeTo =
          caret ??
          (blockRetirement === undefined
            ? projection.addressAt(gap.to, edges?.end)
            : Result.ok(blockRetirement.to));
        if (changeFrom.isErr() || changeTo.isErr())
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        // A replacement of exactly a content control's text goes in the
        // control, as typing over it does, tracked or not. Text added at the
        // control's edge goes in it only when the operation's range is the
        // control's own: one that reaches past the control adds it beside.
        let inside = controlEdgesAt(projection.doc, gap.from, gap.to);
        if (
          gap.from === gap.to &&
          (inside.start === true || inside.end === true)
        ) {
          const edge = projection.doc.resolve(gap.from);
          if (range.from < edge.start() || range.to > edge.end()) inside = {};
        }
        if (
          gap.from === gap.to &&
          (change.start === start || change.start === end) &&
          surveyAcceptedReplacedAnnotations(
            doc,
            range.from,
            range.to,
          ).carried.some((mark) => mark.type.name === "hyperlink")
        ) {
          // A minimal change at the edge of an exact link match still edits
          // that link. A match spanning linked and unlinked text has no
          // shared hyperlink to continue at its edge.
          inside = {
            ...inside,
            ...(change.start === start ? { start: true } : { end: true }),
          };
        }
        if (index === 0) wordsStart = changeFrom.value;
        intents.push({
          type: "replaceText",
          from: changeFrom.value,
          to: changeTo.value,
          text: change.text,
          ...(blockRetirement === undefined
            ? {}
            : { retireCommentIds: blockRetirement.commentIds }),
          ...(sources === undefined ? {} : { formattingSources: sources }),
          ...(Object.keys(inside).length === 0 ? {} : { inside }),
          // Dropped formatting writes the words with none of their own.
          ...(rebuilds ? { runProps: {} } : {}),
          ...(intent.runPropsPatch === undefined
            ? {}
            : { runPropsPatch: intent.runPropsPatch }),
        });
      }
      // The whole match is rewritten, so its words stand together from the
      // first change's start: each span its markers mark takes its emphasis.
      if (wordsStart !== undefined)
        for (const { start: spanStart, end: spanEnd, patch } of emphasized) {
          const { story: wordsStory, blockId: wordsBlockId } = wordsStart;
          intents.push({
            type: "formatRun",
            from:
              spanStart === 0
                ? wordsStart
                : {
                    story: wordsStory,
                    blockId: wordsBlockId,
                    offset: wordsStart.offset + spanStart,
                  },
            to: {
              story: wordsStory,
              blockId: wordsBlockId,
              offset: wordsStart.offset + spanEnd,
            },
            patch,
          });
        }
      if (rebuilds) {
        const patch = droppedParagraphFormatting(paragraph.source.formatting);
        if (Object.keys(patch).length > 0)
          intents.push({
            type: "formatParagraph",
            at: { story, blockId: paragraph.blockId, offset: 0 },
            patch,
          });
      }
      intents.push(...restyle);
    } else if (
      operation.type === "mergeBlockWithNext" &&
      intent.type === "joinParagraphs"
    ) {
      // The separator goes in at the first paragraph's end, before the join;
      // as the merge runs, it goes only where words follow
      // (`mergeIntentsAsItRuns`).
      const separator = operation.separator ?? "";
      if (separator !== "") {
        const at = projection.addressAt(
          paragraph.start + paragraph.node.content.size,
        );
        if (at.isErr())
          return refusal("unsupportedBlock", undefined, at.error.ground);
        intents.push({
          type: "replaceText",
          from: at.value,
          to: at.value,
          text: separator,
        });
      }
      intents.push(intent);
      // The merged paragraph's properties: on the paragraph the join leaves,
      // the second, whose mark remains, unless a direct join keeps the first.
      intents.push(
        ...statedPropertiesIntents({
          story,
          blockId:
            !tracked && intent.survivor === "first"
              ? intent.blockId
              : intent.nextBlockId,
          properties: operation.mergedParagraphProperties,
          mintList,
        }),
      );
    } else if (
      operation.type === "splitBlock" &&
      intent.type === "splitParagraph"
    ) {
      if (tracked && !suggested && end > start) deletionSpans = [range];
      intents.push(intent);
      // Each half's properties, as the legacy engine sets them once the
      // split is made: the first half keeps the paragraph's identity, the
      // second takes the new one.
      for (const [half, properties] of [
        [paragraph.blockId, operation.firstParagraphProperties],
        [intent.newBlockId, operation.secondParagraphProperties],
      ] as const)
        intents.push(
          ...statedPropertiesIntents({
            story,
            blockId: half,
            properties,
            mintList,
          }),
        );
    } else intents.push(intent);
    const nextParagraph =
      operation.type === "mergeBlockWithNext" &&
      intent.type === "joinParagraphs"
        ? projection.paragraph(intent.nextBlockId)
        : undefined;
    // A merge plans with its second paragraph's address: one the projection
    // cannot align is no paragraph to merge with.
    if (
      operation.type === "mergeBlockWithNext" &&
      intent.type === "joinParagraphs" &&
      nextParagraph === undefined
    )
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    let claimedTo = range.to;
    if (operation.type === "mergeBlockWithNext")
      claimedTo = paragraph.start + paragraph.node.content.size;
    if (nextParagraph)
      claimedTo = nextParagraph.start + nextParagraph.node.content.size;
    return Result.ok({
      ...resolvedComment,
      intents,
      normalizations,
      from: range.from,
      to: claimedTo,
      ...(deletionSpans !== undefined && { deletionSpans }),
      ...(blockRetirement === undefined
        ? {}
        : { retireCommentIds: blockRetirement.commentIds }),
    });
  }
}
