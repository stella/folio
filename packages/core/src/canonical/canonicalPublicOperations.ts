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
} from "@stll/docx-core/model";
import {
  applyDocumentOps,
  BATCH_ANNOTATION_KINDS,
  BatchAddressTranslator,
  type BatchAppliedIdentity,
  type BatchBlockAccess,
  type BatchOrderAddress,
  blockCommentRetirement,
  type BlockInsertionPoint,
  combineRecordedRevisions,
  compileEditorIntent,
  contentRank,
  createEditorIntentIdAllocator,
  defaultInsertionGap,
  deletionRemovesBlock,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  DocumentOpRefusal,
  documentStories,
  type EditorIntent,
  editorParagraphGroupsThroughTextBoxes,
  type FinalBreakCandidate,
  type FinalBreakCarrier,
  finalBreakCarrier,
  findStoryBody,
  formatParaId,
  freshCommentId,
  gapOutsideExhaustedComments,
  groupInsertionRuns,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
  type IdBlock,
  idKey,
  type IdLease,
  introducedDocumentIds,
  isBlockBoundary,
  isCommentAnchorCarrierType,
  joinPropertyChangeLink,
  type LeasedId,
  leasedIdCensus,
  locateParagraphThroughTextBoxes,
  type NewListInstance,
  noteDeletionOps,
  OP_STORIES,
  type OpStory,
  orderAddressingBeforeRemoval,
  orderBatchOperations,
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
  type RecordedRevisionIds,
  retainsBoundariesOnTableSideDeletion,
  revisionSpan,
  type RunPropsPatch,
  sharedSpaceIds,
  SPLIT_HALVES,
  type TableInsertionPoint,
  type TextPosition,
  TYPED_TEXT_FORMATTING,
} from "@stll/docx-core/ops";

import { SUGGESTED_SUPPORTED_OPERATION_TYPES } from "../ai-edits/applyTypes";
import { BatchClaims } from "../ai-edits/batch-claims";
import {
  blockContentHash,
  editingBookmarksOf,
} from "../ai-edits/blockContentHash";
import { describeCharacterSplit } from "../ai-edits/character-boundaries";
import {
  buildCleanBlockText,
  resolveCleanTextRange,
} from "../ai-edits/clean-text";
import { directJoinSurvivor, directJoinTakes } from "../ai-edits/directJoin";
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
  paragraphRetirementOf,
} from "../ai-edits/paragraphIdentity";
import {
  firstParagraphJoiningTable,
  inDeletedTablePart,
  insertionAfterPendingBreak,
  joinedFromBefore,
  joinRunsParagraphsInto,
  joinStopsAtTableAfter,
  markJoinsOnFromBefore,
  PENDING_BREAK_TABLE_REFUSAL,
  PENDING_JOIN_INSERTION_REFUSAL,
  type PendingJoinParagraphs,
  pendingJoinParagraphs,
  pendingMarkEditOf,
  pendingMarkEditRefusal,
  pendingParagraphPropertiesRefusal,
  wordsJoinedIntoNone,
} from "../ai-edits/pendingJoin";
import { rangeCommentIdsCoveredOutsideBlock } from "../ai-edits/read";
import { addRetiredCommentReceipts } from "../ai-edits/retired-comment-receipts";
import {
  changedFolioParagraphs,
  collectNoteReferenceLabels,
  hashFolioAIBlockText,
} from "../ai-edits/snapshot";
import {
  isInsertedPPrMark,
  snapshotBatchClaim,
  type SnapshotBatchOperation,
} from "../ai-edits/snapshotBatchFacts";
import {
  mergesRemoveRow,
  type TableRectangle,
  tableRectanglesOverlap,
} from "../ai-edits/table-mutation-plan";
import {
  applyTableRowInsertion,
  describeUnplacedCellTexts,
  findTableColumnInsertion,
  findTableRowInsertion,
  getInsertedPhysicalColumnRows,
  getTableColumnCoordinateKey,
  splitCellParagraphTexts,
} from "../ai-edits/table-row-column-mutations";
import {
  findEnclosingTableCell,
  findEnclosingTableRow,
  findOutermostTableBoundary,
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
  FolioAIEditSkippedOperation,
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
  type FolioDocumentOperationMode,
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
import { paragraphEndsItsContainer } from "../prosemirror/containerFinalParagraph";
import {
  standaloneTableRowsFromProseMirror,
  tableAttrsToFormatting,
} from "../prosemirror/conversion/fromProseDoc";
import { insertionGap } from "../prosemirror/insertionGaps";
import { paragraphLeftAfter } from "../prosemirror/paragraphPropertyCarry";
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
  batchCommentReferenceShift,
  mapIntentPositions,
} from "./batchCommentReferences";
import { createCanonicalBatchReview } from "./canonicalBatchReview";
import {
  canonicalCommentBody,
  compileCanonicalComments,
} from "./canonicalComments";
import { compilerRefusalSkip } from "./canonicalCompilerRefusal";
import {
  insertedCommentRange,
  plainInsertedParagraphIds,
} from "./canonicalInsertedCommentRange";
import { paragraphsPutIn } from "./canonicalInsertedParagraphs";
import {
  planReplayParagraphIds,
  startParagraphAdmissionCursor,
} from "./canonicalInsertionReplayIds";
import { addJoinedParagraphReceipts } from "./canonicalJoinedReceipts";
import {
  CANONICAL_ADMISSION,
  lockViolationBetween,
} from "./canonicalLockGuard";
import { groundForDocumentOpRefusal } from "./canonicalRefusalGrounds";
import { keepStandingRevisionReceipts } from "./canonicalRevisionReceipts";
import type {
  CanonicalCommit,
  CanonicalProjection,
  CanonicalSession,
} from "./canonicalSession";
import { canonicalTrackedBatchFidelityError } from "./canonicalTrackedBatchFidelity";
import { findCommentAnchorParagraph } from "./commentAnchorParagraph";
import { controlEdgesAt } from "./controlEdges";
import { indentationAsRead, spacingSidesAsRead } from "./paragraphPatchAsRead";
import { replacementRunSources } from "./replacementRunSources";

/**
 * The table row or column a deletion removes, as the batch read the table.
 * Claims of one table's row (or column) deletions do not overlap, since each
 * removes its own cells; a second deletion of the same row or column has
 * nothing left of its own to remove and is a no-op, as in the default engine.
 */
type TableLineRemoval = {
  axis: "row" | "column";
  tablePosition: number;
  index: number;
};

const tableLineRemovalKey = ({
  axis,
  tablePosition,
  index,
}: TableLineRemoval) => `${axis}:${tablePosition}:${index}`;

type CanonicalBatchPlan = {
  claim: ReturnType<typeof snapshotBatchClaim>;
  address: BatchOrderAddress;
  removes: TableLineRemoval | null;
  /** The cells a merge or split reshapes, as the batch read its table. */
  cells?: TableRectangle;
  block: number;
  /**
   * The paragraph the edit is addressed through as it runs: `block`, or
   * the one where the insertion lands. A table placement uses a paragraph
   * from the table, so it runs before any removal of that paragraph.
   */
  placedAgainst: number;
  insertionRun: number | null;
};

type CanonicalBatchPlanningOptions = {
  operation: FolioDocumentOperation;
  intents: readonly EditorIntent[];
  from: number;
  to: number;
  /** Where a block insertion is ordered, if not at `from` (`orderedAt`). */
  orderedAt?: number;
  projection: CanonicalProjection;
  tracked: boolean;
  inputIndex: number;
};

const canonicalBatchPlan = ({
  operation,
  intents,
  from,
  to,
  orderedAt,
  projection,
  tracked,
  inputIndex,
}: CanonicalBatchPlanningOptions): CanonicalBatchPlan => {
  const blockId =
    operation.type === "replaceRange" ||
    operation.type === "formatRange" ||
    operation.type === "commentOnRange"
      ? operation.range.blockId
      : operation.blockId;
  const paragraph =
    projection.paragraph(blockId) ??
    panic("A batch operation lost its paragraph", {
      id: operation.id,
    });
  const doc = projection.doc;
  const block = paragraph.start - 1;
  const claim = (item: SnapshotBatchOperation) =>
    snapshotBatchClaim({ item, doc, producesTrackedChanges: tracked });
  const content = (
    item: SnapshotBatchOperation,
    position = from,
  ): CanonicalBatchPlan => ({
    claim: claim(item),
    block,
    placedAgainst: block,
    address: { type: "content", position, rank: 1, inputIndex },
    removes: null,
    insertionRun: null,
  });
  /**
   * A merge's address, at the paragraph's break after the words it reads.
   * With none, the break reads at the paragraph's start, so half a step past
   * it: the merge runs before an insertion before that paragraph, as it does
   * where the break stands after the paragraph's words.
   */
  const mergeAddress = from === paragraph.start ? from + 0.5 : from;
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
  const insertionAnchor = (anchorId: string) => {
    const anchor = projection.paragraph(anchorId);
    if (anchor === undefined)
      return panic("An insertion lost its placement paragraph");
    return anchor.start - 1;
  };
  const cell = () =>
    findEnclosingTableCell(doc, block) ??
    panic("A resolved cell operation lost its source cell", {
      id: operation.id,
    });
  switch (operation.type) {
    case "replaceInBlock":
    case "replaceRange":
    case "deleteNote":
      return content({ type: "text", block, from, to });
    case "splitBlock":
      return content({ type: "split", block, from, to });
    case "formatRange":
    case "commentOnRange":
    case "commentOnBlock":
      return {
        claim: claim({ type: "annotation", block, from, to }),
        block,
        placedAgainst: block,
        address: {
          type: "annotation",
          kind:
            operation.type === "formatRange"
              ? BATCH_ANNOTATION_KINDS.FORMATTING
              : BATCH_ANNOTATION_KINDS.COMMENT,
          position: from,
          inputIndex,
        },
        removes: null,
        insertionRun: null,
      };
    case "replaceBlock":
      return content(
        intents.some((intent) => intent.type === "replaceText")
          ? { type: "rewriteBlock", block }
          : { type: "paragraphProperties", block },
      );
    case "setBlockParagraphProperties":
      return content({ type: "paragraphProperties", block });
    case "mergeBlockWithNext": {
      const join =
        intents.find((intent) => intent.type === "joinParagraphs") ??
        panic("A resolved merge lost its join intent");
      const next =
        projection.paragraph(join.nextBlockId) ??
        panic("A resolved merge lost its second paragraph");
      return content(
        {
          type: "merge",
          block,
          next: next.start - 1,
          joinsNow: !tracked,
          setsProperties: operation.mergedParagraphProperties !== undefined,
        },
        mergeAddress,
      );
    }
    case "deleteBlock":
      return content({
        type: "deleteBlock",
        block,
        end: endOfParagraphWithItsTextBoxes(doc, block),
        node: paragraph.node,
      });
    case "insertBeforeBlock":
    case "insertAfterBlock": {
      // It executes at its text position (the address) and claims the gap.
      const plan = content(
        {
          type: "insertion",
          at: gapAt(operation.type === "insertAfterBlock" ? "after" : "before"),
        },
        orderedAt ?? from,
      );
      // Matching the native owner: redirected or commented insertions do not
      // share a provisional insertion run with their neighbours.
      const hasComment = operation.comment !== undefined;
      const emptyPageBreak =
        tracked && operation.pageBreakBefore === true && operation.text === "";
      // Put after a table, it is placed before the paragraph that follows.
      const placement = intents.find(
        (intent) => intent.type === "insertParagraphs",
      )?.at;
      return {
        ...plan,
        placedAgainst:
          placement?.type === "before" ||
          placement?.type === "after" ||
          placement?.type === "beforeTable" ||
          placement?.type === "afterTable"
            ? insertionAnchor(placement.blockId)
            : block,
        insertionRun: hasComment || emptyPageBreak ? null : from,
      };
    }
    case "insertTable":
    case "insertSignatureTable": {
      const plan = content({
        type: "insertion",
        at: gapAt(operation.position ?? "after"),
      });
      const insertion = intents.find(
        (intent) => intent.type === "tableBlock",
      )?.operation;
      // Placed beside a table, or a paragraph other than the one it names
      // (before the join that paragraph is part of), it needs that block
      // standing when it runs.
      return insertion?.type === DOCUMENT_OP_TYPES.INSERT_TABLE &&
        insertion.anchor !== "containerStart"
        ? { ...plan, placedAgainst: insertionAnchor(insertion.blockId) }
        : plan;
    }
    case "deleteTable": {
      const target = row();
      return content({
        type: "deleteTable",
        position: target.tablePosition,
        node: target.table,
      });
    }
    case "deleteTableRow": {
      const target = row();
      return {
        ...content({
          type: "deleteTableRow",
          deletion: target,
          row: target.table.child(target.rowIndex),
          table: target.table,
        }),
        removes: {
          axis: "row",
          tablePosition: target.tablePosition,
          index: target.rowIndex,
        },
      };
    }
    case "deleteTableColumn": {
      const target = row();
      const column = cell().leftColumnIndex;
      const plan = content({
        type: "deleteTableColumn",
        deletion: { tablePosition: target.tablePosition, columnIndex: column },
      });
      return {
        ...plan,
        address: {
          type: "column",
          tablePosition: target.tablePosition,
          columnIndex: column,
          insertion: false,
          inputIndex,
        },
        removes: {
          axis: "column",
          tablePosition: target.tablePosition,
          index: column,
        },
      };
    }
    case "insertTableColumn": {
      const insertion =
        findTableColumnInsertion({
          doc,
          blockFrom: block,
          position: operation.position ?? "after",
        }) ?? panic("A resolved column insertion lost its source gap");
      const plan = content({
        type: "tableStructure",
        axis: "column",
        target: {
          type: "tableStructure",
          tablePosition: insertion.tablePosition,
        },
      });
      return {
        ...plan,
        address: {
          type: "column",
          tablePosition: insertion.tablePosition,
          columnIndex: insertion.columnIndex,
          insertion: true,
          inputIndex,
        },
      };
    }
    case "insertTableRow":
      return content({
        type: "tableStructure",
        axis: "row",
        target: { type: "tableStructure", tablePosition: row().tablePosition },
      });
    case "mergeTableCells":
    case "splitTableCell": {
      const target = row();
      const source = cell();
      const merge = intents.find(
        (intent) =>
          intent.type === "table" &&
          intent.operation.type === DOCUMENT_OP_TYPES.MERGE_CELLS,
      );
      const rectangleOfMerge = () => {
        if (
          merge?.type !== "table" ||
          merge.operation.type !== DOCUMENT_OP_TYPES.MERGE_CELLS
        )
          return panic("A resolved cell merge lost its rectangle");
        return merge.operation;
      };
      const rectangle =
        operation.type === "mergeTableCells"
          ? rectangleOfMerge()
          : {
              left: source.leftColumnIndex,
              top: source.topRowIndex,
              right: source.rightColumnIndex,
              bottom: source.bottomRowIndex,
            };
      const plan = content({
        type: "tableStructure",
        axis: "cell",
        target: {
          type:
            operation.type === "mergeTableCells" ? "mergeCells" : "splitCell",
          tablePosition: target.tablePosition,
          rectangle,
        },
      });
      return {
        ...plan,
        cells: rectangle,
        address: {
          type: "cell",
          tablePosition: target.tablePosition,
          bottom: rectangle.bottom,
          right: rectangle.right,
          inputIndex,
        },
      };
    }
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

type PlannedOperation = {
  operation: FolioDocumentOperation;
  plan: CanonicalBatchPlan;
  joinsParagraphBefore?: true;
  collapsesRunStart?: true;
  retiresRunBreak?: RunBreak;
  followsTableInsertion?: true;
  removesParagraphBeforeBlock?: true;
};

/** What precedes a run of paragraphs a batch deletes (`finalBreakCarrier`). */
type RunCarrier = Exclude<FinalBreakCarrier<unknown>["type"], "none">;

/** The opening of the last paragraph as it reads after pending joins. */
type RunBreak = { carrier: RunCarrier; block: number };

const ROW_SHIFTED_CELL_SHAPE = "A row edit shifts these cells.";

/**
 * The merges and splits whose cells a batch row edit would shift or remove.
 * They name their cells by row as the batch read the table and run after
 * row edits, so a row edit before the end of the rectangle changes its cells.
 */
const rowShiftedCellShapes = <
  T extends PlannedOperation & { intents: readonly EditorIntent[] },
>(
  items: readonly T[],
): T[] => {
  const boundaries = items.flatMap(({ plan: { claim, removes }, intents }) => {
    if (removes?.axis === "row")
      return [{ table: removes.tablePosition, at: removes.index }];
    return claim.type === "tableStructure" && claim.axis === "row"
      ? intents.flatMap((intent) =>
          intent.type === "tableRow" &&
          intent.operation.type === DOCUMENT_OP_TYPES.INSERT_ROW
            ? [{ table: claim.table, at: intent.operation.at }]
            : [],
        )
      : [];
  });
  return items.filter(({ plan: { address } }) =>
    address.type === "cell"
      ? boundaries.some(
          ({ table, at }) =>
            table === address.tablePosition && at < address.bottom,
        )
      : false,
  );
};

const COLUMN_EDITED_CELL_SHAPE = "A column edit shifts these cells.";

/**
 * The merges and splits in a table the batch inserts or deletes a column of,
 * whatever their order in the request. They name their cells by grid column
 * as the batch read the table, and a column edit moves every column after it
 * and the cells it runs through, so, as `planTableMutations` refuses them on
 * the legacy engine, they are refused in either mode. A merge before a column
 * deletion stays: the merged cell keeps what it took and only narrows. A
 * split does not: a cell the deletion only narrows would leave a half in the
 * removed column, and with it what another operation wrote there, and after
 * the deletion the split is refused already (`BatchClaims`).
 */
const columnEditedCellShapes = <
  T extends PlannedOperation & { intents: readonly EditorIntent[] },
>(
  items: readonly T[],
): T[] => {
  const tables = new Set(
    items.flatMap(({ plan: { address, claim }, intents }) => {
      if (claim.type === "tableStructure" && claim.axis === "column")
        return [claim.table];
      // Removing the final column compiles to a table deletion. Its public
      // address still names the column and claims the same cell geometry.
      return address.type === "column" &&
        intents.some(
          (intent) =>
            intent.type === "tableBlock" &&
            intent.operation.type === DOCUMENT_OP_TYPES.DELETE_TABLE,
        )
        ? [address.tablePosition]
        : [];
    }),
  );
  const columnsDeleted = new Set(
    items.flatMap(({ plan: { address } }) =>
      address.type === "column" && !address.insertion
        ? [address.tablePosition]
        : [],
    ),
  );
  if (tables.size === 0 && columnsDeleted.size === 0) return [];
  return items.filter(
    ({ operation, plan: { address } }) =>
      address.type === "cell" &&
      (operation.type === "mergeTableCells" ||
        operation.type === "splitTableCell") &&
      (tables.has(address.tablePosition) ||
        (operation.type === "splitTableCell" &&
          columnsDeleted.has(address.tablePosition))),
  );
};

const ROW_CLOSING_CELL_SHAPE = "Another merge removes this row.";

type RowClosingCellShapesOptions<T> = {
  /** The batch's operations, in the order it requests them. */
  items: readonly T[];
  doc: PMNode;
};

/**
 * The merges and splits whose cells a merge of the batch in their table
 * would move. A merge that leaves a row nothing it starts removes the row,
 * and the batch names every merge and split by row as it read the table, so
 * as `planTableMutations` does: the first merge stays, a later one whose
 * cells and the earlier ones' would empty a row is refused, and so is a
 * split in a table whose merges empty a row, whatever the order.
 */
const rowClosingCellShapes = <T extends PlannedOperation>({
  items,
  doc,
}: RowClosingCellShapesOptions<T>): T[] => {
  const kept = new Map<number, TableRectangle[]>();
  const refused: T[] = [];
  for (const item of items) {
    const { operation, plan } = item;
    if (operation.type !== "mergeTableCells" || plan.address.type !== "cell")
      continue;
    const cells =
      plan.cells ?? panic("A resolved cell merge lost its rectangle");
    const table = plan.address.tablePosition;
    const earlier = kept.get(table) ?? [];
    const rectangles = [...earlier, cells];
    if (
      earlier.length > 0 &&
      mergesRemoveRow({ doc, tablePosition: table, rectangles })
    ) {
      refused.push(item);
      continue;
    }
    kept.set(table, rectangles);
  }
  for (const item of items) {
    const { address } = item.plan;
    if (item.operation.type !== "splitTableCell" || address.type !== "cell")
      continue;
    const merges = kept.get(address.tablePosition);
    if (
      merges !== undefined &&
      mergesRemoveRow({
        doc,
        tablePosition: address.tablePosition,
        rectangles: merges,
      })
    )
      refused.push(item);
  }
  return refused;
};

const OVERLAPPING_CELL_SHAPE = "An earlier edit reshapes these cells.";

/**
 * The merges and splits whose cells an earlier one of the batch in their
 * table reshapes too. Each names its cells as the batch read the table, so
 * once the other has run its rectangle can cut the cell that one made; as
 * `planTableMutations` does, the first stays and a later one is refused,
 * whatever the mode.
 */
const overlappingCellShapes = <T extends PlannedOperation>(
  items: readonly T[],
): T[] => {
  const kept: { table: number; cells: TableRectangle }[] = [];
  return items.filter(({ plan: { address, cells } }) => {
    if (address.type !== "cell" || cells === undefined) return false;
    const table = address.tablePosition;
    if (
      kept.some(
        (other) =>
          other.table === table && tableRectanglesOverlap(other.cells, cells),
      )
    )
      return true;
    kept.push({ table, cells });
    return false;
  });
};

type CanonicalBatchOrderOptions<
  T extends PlannedOperation & Pick<PreparedOperation, "intents">,
> = {
  items: readonly T[];
  doc: PMNode;
  readsIncomingJoin: (item: T) => boolean;
  mode: FolioDocumentOperationMode;
};

/**
 * A paragraph's mark, as a block an operation addresses or removes: no
 * block position is negative.
 */
const markOf = (block: number): number => -block - 1;

/**
 * The paragraphs that go with the row or table a deletion naming the one at
 * `block` removes, those of its nested tables included.
 */
const removedTableParagraphs = (
  doc: PMNode,
  type: "deleteTable" | "deleteTableRow",
  block: number,
): number[] => {
  const row = findEnclosingTableRow(doc, block);
  if (row === null) return panic("A planned table deletion lost its row");
  const removed =
    type === "deleteTable"
      ? { node: row.table, position: row.tablePosition }
      : { node: row.table.child(row.rowIndex), position: row.rowPosition };
  const blocks: number[] = [];
  removed.node.descendants((child, offset) => {
    if (child.type.name !== "paragraph") return true;
    blocks.push(removed.position + 1 + offset);
    return false;
  });
  return blocks;
};

const orderCanonicalBatch = <
  T extends PlannedOperation & Pick<PreparedOperation, "intents">,
>({
  items,
  doc,
  readsIncomingJoin,
  mode,
}: CanonicalBatchOrderOptions<T>): {
  ordered: T[];
  insertionAfterSplit: ReadonlyMap<T, string>;
  retirementBefore: (item: T) => T | undefined;
  collapsedRunStarts: ReadonlySet<T>;
} => {
  const deletionOf = new Map<number, T>();
  const retirementOf = new Map<number, T>();
  const splitsOf = new Map<number, T[]>();
  const directTableDeletionOf = new Map<number, T>();
  for (const item of items) {
    const { claim, block } = item.plan;
    if (claim.type === "deleteBlock") {
      deletionOf.set(block, item);
      // A closing suggestion retires its predecessor's break, even across
      // paragraphs whose words and marks are already struck.
      const carrier = claim.paragraphsBefore.at(0);
      if (
        mode === "suggested" &&
        carrier?.keepsBreak &&
        joinedFromBefore(doc, carrier.block) === null &&
        item.plan.address.type === "content" &&
        item.plan.address.position < block
      )
        retirementOf.set(carrier.block, item);
    }
    if (claim.type === "split") {
      const splits = splitsOf.get(block) ?? [];
      splits.push(item);
      splitsOf.set(block, splits);
    }
    if (
      mode === "direct" &&
      claim.type === "tableRemoval" &&
      claim.axis === "table"
    )
      directTableDeletionOf.set(claim.table, item);
  }
  const precedingTableDeletionOf = new Map<T, T>();
  if (directTableDeletionOf.size > 0) {
    for (const item of deletionOf.values()) {
      if (!item.removesParagraphBeforeBlock) continue;
      const at = doc.resolve(item.plan.block);
      let position = at.pos;
      for (let index = at.index() - 1; index >= 0; index--) {
        position -= at.parent.child(index).nodeSize;
        const tableDeletion = directTableDeletionOf.get(position);
        if (tableDeletion === undefined) break;
        precedingTableDeletionOf.set(item, tableDeletion);
      }
    }
  }
  const deleted = new Set(deletionOf.keys());
  const joinedAway = new Set(
    items.flatMap(({ plan }) =>
      plan.claim.type === "merge" && plan.claim.joinsNow ? [plan.block] : [],
    ),
  );
  // A tracked join retracting a split can consume the very mark an
  // earlier join writes to. Preserve that order so the final explicit
  // properties are applied after the split is taken back.
  const retractingJoins = new Map<number, number>();
  for (const { plan } of items)
    if (
      plan.claim.type === "merge" &&
      !plan.claim.joinsNow &&
      isInsertedPPrMark(doc.nodeAt(plan.block)?.attrs["pPrMark"])
    )
      retractingJoins.set(plan.block, plan.address.inputIndex);
  const deletedSplits = new Set(
    items.flatMap(({ operation, plan }) => {
      if (
        operation.type !== "deleteBlock" ||
        !isInsertedPPrMark(doc.nodeAt(plan.block)?.attrs["pPrMark"])
      )
        return [];
      const end = endOfParagraphWithItsTextBoxes(doc, plan.block);
      if (doc.resolve(end).nodeAfter?.type.name !== "paragraph") return [];
      return items.some(
        ({ operation: other, plan: otherPlan }) =>
          other.type === "insertTable" &&
          other.position !== "before" &&
          otherPlan.block === plan.block &&
          otherPlan.claim.type === "insertion" &&
          otherPlan.claim.at === end,
      )
        ? [plan.block]
        : [];
    }),
  );
  const precedingSplitOf = new Map<T, T>();
  const insertionAfterSplit = new Map<T, string>();
  for (const item of items) {
    const { operation, plan } = item;
    if (
      operation.type !== "insertBeforeBlock" ||
      plan.claim.type !== "insertion" ||
      plan.placedAgainst === plan.block ||
      plan.address.type !== "content"
    )
      continue;
    // A gap after a redirected paragraph already runs before its interior
    // split in document order. Only a before-anchor follows the split.
    const insertion = item.intents.find(
      (intent) => intent.type === "insertParagraphs",
    );
    if (insertion?.at.type !== "before") continue;
    const precedingSplit = splitsOf
      .get(plan.placedAgainst)
      ?.filter(
        ({ plan: splitPlan }) =>
          splitPlan.address.type === "content" &&
          splitPlan.address.inputIndex < plan.address.inputIndex,
      )
      .toSorted((left, right) => {
        if (
          left.plan.address.type !== "content" ||
          right.plan.address.type !== "content"
        )
          return 0;
        return left.plan.address.position - right.plan.address.position;
      })
      .at(0);
    if (precedingSplit === undefined) continue;
    const newBlockId = precedingSplit.intents.find(
      (intent) => intent.type === "splitParagraph",
    )?.newBlockId;
    if (newBlockId === undefined)
      return panic("A planned split lost its second paragraph");
    precedingSplitOf.set(item, precedingSplit);
    insertionAfterSplit.set(item, newBlockId);
  }
  /**
   * The batch's deletion of the first of the paragraphs it deletes in a row
   * right before the paragraph at `block`, if it deletes the one before it,
   * and what precedes the run, as `finalBreakCarrier` reads it: `kept` when
   * a paragraph the batch keeps stands there to take the break, `runStart`
   * at the container's start or another block. Tracked, a paragraph a
   * pending deletion already takes whole stands in the run.
   */
  const deletedRunBeforeBlock = (
    block: number,
    tracked: boolean,
  ): { first: T; carrier: RunCarrier } | undefined => {
    const at = doc.resolve(block);
    let position = block;
    let first: T | undefined;
    for (let index = at.index() - 1; index >= 0; index--) {
      const previous = at.parent.child(index);
      position -= previous.nodeSize;
      if (standsBesideBlocks(previous)) continue;
      const deletion = deletionOf.get(position);
      if (deletion === undefined && tracked && goesWholeOnAcceptance(previous))
        continue;
      if (deletion === undefined) {
        if (first === undefined) return undefined;
        return {
          first,
          carrier: previous.type.name === "paragraph" ? "kept" : "runStart",
        };
      }
      first = deletion;
    }
    return first === undefined ? undefined : { first, carrier: "runStart" };
  };
  /** The run's first paragraph a final deletion collapses into. */
  const collapsedRunStart = (item: T): T => {
    const run = deletedRunBeforeBlock(item.plan.block, false);
    return run?.carrier === "runStart"
      ? run.first
      : panic("A run collapsing to its start lost its first deletion");
  };
  const collapsedRunStarts = new Set(
    items.flatMap((item) =>
      item.collapsesRunStart === true ? [collapsedRunStart(item)] : [],
    ),
  );
  // Tracked, a merge from a source already pending whole removal into a
  // paragraph an earlier operation deletes runs after that deletion, which
  // the separator then joins past.
  const mergesAfterDeletion = new Map<T, T>();
  const retainedMergeSources = new Map<T, number>();
  if (mode === "tracked-changes")
    for (const item of items) {
      const { operation, plan } = item;
      if (
        operation.type !== "mergeBlockWithNext" ||
        (operation.separator ?? "") === "" ||
        plan.claim.type !== "merge"
      )
        continue;
      const deletion = deletionOf.get(plan.claim.next);
      if (
        deletion === undefined ||
        deletion.plan.address.inputIndex >= plan.address.inputIndex
      )
        continue;
      const source = doc.nodeAt(plan.block);
      if (source === null || !goesWholeOnAcceptance(source)) continue;
      mergesAfterDeletion.set(item, deletion);
      retainedMergeSources.set(deletion, plan.block);
    }
  // A later insertion follows the joined paragraph. Running it first
  // would retire its own break and lend its style to the deleted words.
  const retirementBefore = ({ operation, plan }: T): T | undefined => {
    if (operation.type !== "insertAfterBlock") return undefined;
    const closing = retirementOf.get(plan.placedAgainst);
    return closing !== undefined &&
      closing.plan.address.inputIndex < plan.address.inputIndex
      ? closing
      : undefined;
  };
  const address = (item: T): BatchOrderAddress => {
    const { operation, plan } = item;
    if (plan.address.type !== "content") return plan.address;
    const planned = plan.address;
    /** This operation's address right after `deletion`, `steps` ranks on. */
    const following = (deletion: T, steps: number): BatchOrderAddress => {
      const before = address(deletion);
      return before.type === "content"
        ? { ...planned, position: before.position, rank: before.rank + steps }
        : planned;
    };
    const closing = retirementBefore(item);
    if (closing !== undefined) return following(closing, 1);
    // A pending join can place an insertion against its source paragraph even
    // though the insertion names the join's destination. If an earlier batch
    // operation splits that source, run the insertion after the last split so
    // it lands beside the same half as it does one operation at a time.
    const precedingSplit = precedingSplitOf.get(item);
    if (precedingSplit !== undefined) return following(precedingSplit, 1);
    // The paragraph between tables can go whole only after the batch has
    // removed the tables before it. Tables after it already run first.
    const precedingTableDeletion = precedingTableDeletionOf.get(item);
    if (precedingTableDeletion !== undefined)
      return following(precedingTableDeletion, 1);
    // A direct merge into a deleted paragraph joins what follows it.
    const deletion =
      plan.claim.type === "merge" && plan.claim.joinsNow
        ? deletionOf.get(plan.claim.next)
        : mergesAfterDeletion.get(item);
    if (deletion !== undefined) return following(deletion, 2);
    const retirement = item.retiresRunBreak;
    const run =
      operation.type === "deleteBlock"
        ? deletedRunBeforeBlock(
            retirement?.block ?? plan.block,
            retirement !== undefined,
          )
        : undefined;
    // A direct deletion that joins the paragraph before it as it runs goes
    // after the batch's deletions of the paragraphs right before it, so it
    // joins the one that stays; so does a tracked one retiring the break of
    // the kept paragraph before them. Retiring the break of a run back to the
    // container's start or a table, it runs before the run's first paragraph
    // is deleted, and takes that paragraph's properties.
    if (
      run?.carrier === "kept" &&
      (item.joinsParagraphBefore === true || retirement?.carrier === "kept")
    )
      return following(run.first, 1);
    if (run?.carrier === "runStart" && retirement?.carrier === "runStart")
      return following(run.first, -1);
    // So does a direct one collapsing a run back to its start, joining the
    // run's first paragraph while that paragraph holds its words and gives
    // the joined one its properties; that paragraph's deletion follows.
    if (item.collapsesRunStart === true)
      return following(collapsedRunStart(item), -1);
    const hasDeletedSplit = deletedSplits.has(plan.block);
    const directCarrierDeletion =
      mode === "direct" &&
      operation.type === "deleteBlock" &&
      plan.address.type === "content" &&
      plan.address.position < plan.block;
    const baseRank = contentRank(operation, { hasDeletedSplit });
    return {
      ...plan.address,
      position:
        hasDeletedSplit &&
        operation.type === "deleteBlock" &&
        plan.claim.type === "deleteBlock"
          ? plan.claim.end
          : plan.address.position,
      rank: directCarrierDeletion ? baseRank + 1 : baseRank,
    };
  };
  // Text edits use the pre-batch paragraph's ID and offsets. Block operations
  // can instead rebind their target after a terminal deletion joins it away.
  const textAt = (block: number): `text:${number}` => `text:${block}`;
  /** Where a pending join ends: deleting or joining its last paragraph moves it on. */
  const joinEndAt = (block: number): `join-end:${number}` =>
    `join-end:${block}`;
  /** The last paragraph of the pending join the one at `block` is part of. */
  const pendingJoinEnd = (item: T): number | undefined => {
    const { block } = item.plan;
    const paragraph = doc.nodeAt(block);
    if (paragraph?.type.name !== "paragraph") return undefined;
    const left = markGoesWhenAccepted(paragraph.attrs["pPrMark"])
      ? paragraphLeftAfter({ doc, paragraphPos: block })
      : null;
    if (left !== null) {
      // Retracting an inserted receiver moves the end of the join. An
      // original receiver keeps its mark until the deletion is accepted.
      const deletion = deletionOf.get(left);
      if (
        mode === "suggested" &&
        item.operation.type === "insertBeforeBlock" &&
        isInsertedPPrMark(doc.nodeAt(left)?.attrs["pPrMark"]) &&
        deletion !== undefined &&
        deletion.plan.address.inputIndex < item.plan.address.inputIndex
      )
        return undefined;
      return left;
    }
    if (joinedFromBefore(doc, block) === null) return undefined;
    // A whole deletion before this block leaves nothing joined to it. Its
    // own merge must then run before an insertion copies its formatting.
    return readsIncomingJoin(item) ? block : undefined;
  };
  const access = (
    item: T,
  ): BatchBlockAccess<
    number | ReturnType<typeof textAt> | ReturnType<typeof joinEndAt>
  > => {
    const { operation, plan } = item;
    const claim = plan.claim;
    if (claim.type === "merge") {
      // A merge across an already deleted break changes the receiver's
      // properties without retiring it. A later insertion before it reads
      // those properties as it runs.
      if (
        !claim.joinsNow &&
        claim.setsProperties &&
        isDeletedPPrMark(doc.nodeAt(plan.block)?.attrs["pPrMark"])
      )
        return { addresses: [plan.block], removes: [joinEndAt(plan.block)] };
      const retraction = retractingJoins.get(claim.next);
      if (retraction !== undefined && retraction > plan.address.inputIndex)
        return {
          addresses: [plan.block, joinEndAt(claim.next)],
          removes: [joinEndAt(plan.block)],
        };
      return {
        addresses: [plan.block],
        removes: [
          ...(claim.joinsNow
            ? directJoinTakes(plan.block, claim.next)
            : [claim.next]),
          joinEndAt(plan.block),
        ],
      };
    }
    if (operation.type === "deleteTable" || operation.type === "deleteTableRow")
      return {
        addresses: [],
        removes: removedTableParagraphs(doc, operation.type, plan.block),
      };
    if (plan.address.type === "column" || plan.address.type === "cell")
      return { addresses: [], removes: [] };
    // A paragraph put beside a pending join copies the paragraph that join
    // leaves, as the batch reads it, so it runs while the join ends there.
    const joinEnd =
      operation.type === "insertBeforeBlock" ||
      operation.type === "insertAfterBlock"
        ? pendingJoinEnd(item)
        : undefined;
    if (
      operation.type === "insertBeforeBlock" &&
      joinEnd === undefined &&
      joinedAway.has(plan.block)
    )
      return { addresses: [], removes: [] };
    // An edit of a paragraph's properties addresses its mark too.
    if (claim.type === "paragraphProperties")
      return { addresses: [plan.block, markOf(plan.block)], removes: [] };
    if (claim.type === "text" || claim.type === "rewriteBlock")
      return { addresses: [plan.block, textAt(plan.block)], removes: [] };
    // An insertion needs the block it is placed against, as well as the
    // one it names, still standing when it runs.
    if (claim.type !== "deleteBlock")
      return {
        addresses: [
          plan.block,
          ...(plan.placedAgainst === plan.block ? [] : [plan.placedAgainst]),
          ...(joinEnd === undefined ? [] : [joinEndAt(joinEnd)]),
        ],
        removes: [],
      };
    const at = doc.resolve(plan.block);
    const paragraph =
      doc.nodeAt(plan.block) ??
      panic("A planned deletion lost its source paragraph");
    const before: FinalBreakCandidate<number>[] = [];
    let position = plan.block;
    for (let index = at.index() - 1; index >= 0; index--) {
      const previous = at.parent.child(index);
      position -= previous.nodeSize;
      if (standsBesideBlocks(previous)) continue;
      if (previous.type !== paragraph.type) break;
      before.push({ paragraph: position, deleted: deleted.has(position) });
    }
    const appended = items.some(
      ({ operation: other, plan: otherPlan }) =>
        otherPlan.block === plan.block &&
        (other.type === "insertAfterBlock" ||
          (other.type === "insertTable" && other.position !== "before")),
    );
    // A paragraph the batch puts right before it stays and takes its break.
    const prepended = items.some(
      ({ operation: other, plan: otherPlan }) =>
        otherPlan.block === plan.block && other.type === "insertBeforeBlock",
    );
    const carrier = finalBreakCarrier(before);
    const removes = deletionRemovesBlock({
      endsContainer:
        !appended && paragraphEndsItsContainer(at, paragraph.type.name),
      carrier: prepended ? "kept" : carrier.type,
    });
    // Resolved from before it, the deletion retires the break of the
    // paragraph the batch keeps there: a property edit of that paragraph
    // runs first, as one at a time.
    const takesCarrierMark =
      !prepended &&
      carrier.type === "kept" &&
      plan.address.type === "content" &&
      plan.address.position < plan.block;
    // A direct final deletion can join the preceding paragraph into its
    // own identity. Text edits to either source paragraph must run first.
    const takesCarrierIdentity =
      mode === "direct" &&
      takesCarrierMark &&
      item.intents.some(
        (intent) =>
          intent.type === "joinParagraphs" &&
          intent.survivor === SPLIT_HALVES.SECOND,
      );
    // Tracked, a pending join runs the paragraphs right before it into it:
    // deleting it moves where their words join, so what addresses them runs
    // first. A merge explicitly scheduled after that deletion can still
    // address its source.
    const tracked = mode === "tracked-changes";
    const joined: number[] = [];
    if (tracked && !isDeletedPPrMark(paragraph.attrs["pPrMark"]))
      for (const { paragraph: previous } of before) {
        if (!isDeletedPPrMark(doc.nodeAt(previous)?.attrs["pPrMark"])) break;
        if (previous !== retainedMergeSources.get(item)) joined.push(previous);
      }
    return {
      addresses:
        tracked && isDeletedPPrMark(paragraph.attrs["pPrMark"])
          ? [plan.block]
          : [],
      removes: [
        ...(removes || item.followsTableInsertion === true ? [plan.block] : []),
        ...(takesCarrierMark ? [markOf(carrier.paragraph)] : []),
        ...(takesCarrierIdentity
          ? directJoinTakes(carrier.paragraph, plan.block).map(textAt)
          : []),
        ...joined,
        joinEndAt(plan.block),
      ],
    };
  };
  const runs = groupInsertionRuns(
    orderBatchOperations(items, address),
    ({ plan }) => plan.insertionRun,
    ({ operation }) => operation.type === "setBlockParagraphProperties",
  );
  return {
    ordered: orderAddressingBeforeRemoval(runs, (run) => ({
      addresses: run.flatMap((item) => access(item).addresses),
      removes: run.flatMap((item) => access(item).removes),
    })).flat(),
    insertionAfterSplit,
    retirementBefore,
    collapsedRunStarts,
  };
};

type CanonicalPublicOperationRefusal = NonNullable<
  FolioAIEditSkippedOperation["canonicalRefusal"]
>;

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
   * A deletion of the whole paragraph by its identity, with a block after
   * it: an insertion beside that paragraph keeps its own anchor.
   */
  removesParagraphBeforeBlock?: true;
  /**
   * Resolved beside a paragraph no paragraph follows, counting on the
   * batch's other half there: the deletion of that paragraph, or an
   * insertion after it. Without that half it resolves again on its own.
   */
  besideDeletion?: true;
  /**
   * Where a block insertion put before a paragraph the batch deletes runs,
   * when it lands after that paragraph instead: at the paragraph it was put
   * before, as the same tracked insertion runs, so the batch's edits of that
   * paragraph's properties ordered before it are in its copy in every mode.
   * It still runs before the deletion, which removes what it addresses.
   */
  orderedAt?: number;
  /**
   * A direct deletion of a paragraph no paragraph follows, which joins the
   * paragraph before it: the one before it when the deletion runs, which an
   * insertion the batch order runs first may have put there.
   */
  joinsParagraphBefore?: true;
  /**
   * A tracked deletion of a paragraph no paragraph follows, which retires
   * the break before it: the break of the paragraph before it when the
   * deletion runs, which an insertion the batch order runs first may have
   * put there.
   */
  retiresBreakBefore?: true;
  /**
   * A deletion of a paragraph with no paragraph before it but one the batch
   * puts there, after the table before it or beside it: that insertion runs
   * first, and the deletion takes the paragraph it put there as the one
   * before it.
   */
  followsTableInsertion?: true;
  /**
   * A direct deletion of a container's final paragraph whose batch deletes
   * every paragraph before it back to the container's start or another
   * block (`finalBreakCarrier`'s `runStart`): it runs before the first one's
   * deletion and joins into that paragraph, keeping its own identity and
   * that paragraph's properties; the first one's deletion then clears the
   * words the join brought.
   */
  collapsesRunStart?: true;
  /**
   * A tracked deletion of a container's final paragraph whose batch deletes
   * the paragraphs right before it. With a kept one before them, it runs
   * after their deletions, so it retires the break before them; back to the
   * container's start or another block, it runs before the first one's
   * deletion, retiring that paragraph's break and taking its properties.
   */
  retiresRunBreak?: RunBreak;
  /**
   * A direct deletion of a paragraph that another paragraph follows, which
   * the batch may delete first: then it deletes a final paragraph as it runs.
   */
  mayEndContainer?: true;
  /**
   * A deletion of a paragraph that stands between two tables once the
   * batch's blocks land (`deletedParagraphPlacement`): it takes the words
   * only, in every mode, and nothing as it runs takes the paragraph whole.
   */
  keepsTablesApart?: true;
  /**
   * A deletion of a paragraph that ends a section before a table or a content
   * control and keeps its mark and break: the paragraph before it as it runs
   * joins into that mark (`sectionEndDeletionAsItRuns`).
   */
  keepsSectionBreak?: true;
  /**
   * A deletion of a paragraph the batch puts a table right before
   * (`lastPutBetween`): once that table lands, no paragraph stands before
   * it, so tracked, it takes back no break before it as it runs
   * (`takenOverBreakRetractionAsItRuns`), whichever of the two runs first.
   */
  followsPutTable?: true;
  /**
   * The paragraph whose stated properties a block insertion copies, and the
   * paragraphs it inserts from a given copy. The batch runs in its execution
   * order, so the copy is read when the insertion runs: an edit of that
   * paragraph's properties the order runs first is in it.
   */
  inheritsFrom?: {
    blockId: string;
    /** Start of this paragraph in the batch's input projection. */
    position: number;
    /** First paragraph after a block an earlier input put in this join. */
    joinStart: string | undefined;
    /** The paragraph's own break was already pending removal when read. */
    markDeleted: boolean;
    /**
     * The insertion goes right after the paragraph it copies, which keeps its
     * own properties even when the batch joins it to the next one first.
     */
    followsAnchor: boolean;
    /** The operation names this paragraph, not a paragraph a join reaches. */
    namesSource: boolean;
    paragraphs: (lent: LentProperties) => Paragraph[];
  };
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

const placesTable = (
  operation: FolioDocumentOperation,
): operation is TableInsertion =>
  operation.type === "insertTable" || operation.type === "insertSignatureTable";

const placesBlock = (
  operation: FolioDocumentOperation,
): operation is BlockInsertion | TableInsertion =>
  isBlockInsertion(operation) || placesTable(operation);

/** The side of the block it names that an insertion puts its block on. */
const placementSide = (
  operation: BlockInsertion | TableInsertion,
): "before" | "after" => {
  switch (operation.type) {
    case "insertBeforeBlock":
      return "before";
    case "insertAfterBlock":
      return "after";
    case "insertTable":
    case "insertSignatureTable":
      return operation.position ?? "after";
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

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

/**
 * Whether the block a batch puts on `side` of a block, of `placed` beside it
 * in input order, that lands furthest from it is a table: those land in that
 * order, so the last put after it is right before the block after, and the
 * first put before it right after the block before.
 */
const outermostPutIsTable = (
  placed: readonly (BlockInsertion | TableInsertion)[],
  side: "before" | "after",
): boolean => {
  const onSide = placed.filter(
    (operation) => placementSide(operation) === side,
  );
  const outermost = side === "after" ? onSide.at(-1) : onSide.at(0);
  return outermost !== undefined && placesTable(outermost);
};

type DeletedParagraphPlacementOptions = {
  /** The batch's insertions beside the paragraph, in input order. */
  beside: readonly (BlockInsertion | TableInsertion)[];
  /**
   * The last block the batch puts right before the paragraph that stands
   * there when the deletion runs (`lastPutBetween`).
   */
  lastBefore: BlockInsertion | TableInsertion | undefined;
  /** The first block the batch puts in the gap after the paragraph. */
  firstAfter: BlockInsertion | TableInsertion | undefined;
  /** Whether a table precedes the paragraph if nothing is put right before it. */
  tableBefore: boolean;
  /** Whether a table follows the paragraph if nothing is put right after it. */
  tableAfter: boolean;
  /**
   * What follows the paragraph as the batch runs, before its blocks beside
   * it land: a paragraph, another block, or nothing.
   */
  after: "paragraph" | "block" | "none";
  /**
   * Whether the paragraph ends a section before that block and keeps its
   * mark with the break: what the batch puts before it stays before it.
   */
  keepsSectionMark: boolean;
  /** Whether moving insertions after the source would cross a retained boundary. */
  preservesRangeOrder: () => boolean;
};

/**
 * Where a batch's blocks beside a paragraph it deletes land, in every mode:
 *
 * - `keepsTablesApart`: once they land, a table stands right before the
 *   paragraph and another right after it: the last block put before it that
 *   stands there when it is deleted (`lastPutBetween`) is a table, or, with
 *   none, the block before it; so is the first put after it, or, with none,
 *   the block after it, unless the batch deletes that one.
 *   The paragraph stays between them, its words removed directly and deleted
 *   when tracked, so accepting keeps its mark there and the tables apart, as
 *   the direct deletion does. Every block stays on its side.
 * - `placedAfter`: a table or another block, not a paragraph, follows it.
 *   Applied directly, from the first paragraph put before it, the blocks put
 *   before it go after it instead, ahead of the ones put after it, so they
 *   land in the requested order. The deletion then removes it by identity
 *   with a paragraph after it, and that paragraph keeps its own properties.
 *   Tracked, or when the source keeps range boundaries before a table, each
 *   block stays on its side so an insertion cannot cross those positions.
 * - `inPlace`: a paragraph or nothing follows it; every block lands where it
 *   was put.
 */
type DeletedParagraphPlacement =
  | { type: "keepsTablesApart" }
  | { type: "placedAfter"; operationIds: ReadonlySet<string> }
  | { type: "inPlace" };

const deletedParagraphPlacement = ({
  beside,
  lastBefore,
  firstAfter,
  tableBefore,
  tableAfter,
  after,
  keepsSectionMark,
  preservesRangeOrder,
}: DeletedParagraphPlacementOptions): DeletedParagraphPlacement => {
  const before = beside.filter(
    (operation) => placementSide(operation) === "before",
  );
  const precededByTable =
    lastBefore === undefined ? tableBefore : placesTable(lastBefore);
  const followedByTable =
    firstAfter === undefined ? tableAfter : placesTable(firstAfter);
  if (precededByTable && followedByTable) return { type: "keepsTablesApart" };
  if (after !== "block" || keepsSectionMark) return { type: "inPlace" };
  const firstParagraph = before.findIndex(
    (operation) => operation.type === "insertBeforeBlock",
  );
  if (firstParagraph >= 0 && preservesRangeOrder()) return { type: "inPlace" };
  return {
    type: "placedAfter",
    operationIds: new Set(
      firstParagraph < 0
        ? []
        : before.slice(firstParagraph).map(({ id }) => id),
    ),
  };
};

type ProjectedParagraph = NonNullable<
  ReturnType<CanonicalProjection["paragraph"]>
>;

type TableLandsBesideOptions = {
  /** The paragraph id the batch's blocks are put beside. */
  blockId: string;
  side: "before" | "after";
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
  besideDeletions: BesideDeletions;
};

/**
 * Whether the block the batch puts on `side` of a paragraph furthest from
 * it is a table that lands right beside it, not beside the pending join the
 * paragraph is part of (`besidePendingJoin`).
 */
const tableLandsBeside = ({
  blockId,
  side,
  projection,
  noteReferences,
  besideDeletions,
}: TableLandsBesideOptions): boolean => {
  const paragraph = projection.paragraph(blockId);
  return (
    paragraph !== undefined &&
    outermostPutIsTable(besideDeletions.placedBeside(blockId), side) &&
    besidePendingJoin({ side, paragraph, projection, noteReferences }).place
      .blockId === blockId
  );
};

type TableLandsAfterOptions = Omit<
  TableLandsBesideOptions,
  "blockId" | "side"
> & {
  paragraph: ProjectedParagraph;
};

/**
 * Whether, applied directly, a table lands right after `paragraph`: the
 * first block the batch puts after it is one, or, with none there, the first
 * it puts before the paragraph after it. No paragraph follows it then. One
 * whose own break is under review keeps the paragraph after it instead.
 */
const tableLandsAfter = ({
  paragraph,
  projection,
  noteReferences,
  besideDeletions,
}: TableLandsAfterOptions): boolean => {
  if (paragraph.node.attrs["pPrMark"] != null) return false;
  const first = besideDeletions
    .placedBeside(paragraph.blockId)
    .find((operation) => placementSide(operation) === "after");
  if (first !== undefined) return placesTable(first);
  const next = projection.doc.resolve(
    positionAfter(paragraph, projection.doc),
  ).nodeAfter;
  const nextId: unknown =
    next?.type.name === "paragraph" ? next.attrs["paraId"] : undefined;
  return (
    typeof nextId === "string" &&
    tableLandsBeside({
      blockId: nextId,
      side: "before",
      projection,
      noteReferences,
      besideDeletions,
    })
  );
};

type LastPutBetweenOptions = {
  besideDeletions: BesideDeletions;
  /** The paragraph before the gap, if one stands there. */
  before: unknown;
  /** The paragraph after it. */
  blockId: string;
  /**
   * The first of the paragraphs a pending deletion takes whole right before
   * it, which a block put before it lands before.
   */
  opening?: string | undefined;
  /**
   * Whether `blockId` ends its container: its deletion reads the finished
   * batch, every block before it standing.
   */
  endsContainer?: boolean;
  inputOrder: readonly FolioDocumentOperation[];
};

/**
 * The last block the batch puts in the gap before `blockId` that stands
 * there when the batch deletes it: one gap's blocks land in batch order.
 * Tables in the gap land before the deletion, because removing the paragraph
 * first would join the surrounding tables; a block named by the paragraph
 * also needs it standing. Otherwise blocks put after the paragraph before it
 * land after the deletion, as one at a time, unless `blockId` ends its
 * container.
 */
const lastPutBetween = ({
  besideDeletions,
  before,
  blockId,
  opening,
  endsContainer = false,
  inputOrder,
}: LastPutBetweenOptions) => {
  const order = (id: string) =>
    inputOrder.findIndex((other) => other.id === id);
  const gap = [
    ...(typeof before === "string"
      ? besideDeletions.placedBeside(before)
      : []
    ).filter((placed) => placementSide(placed) === "after"),
    ...[blockId, ...(opening === undefined ? [] : [opening])]
      .flatMap((id) => besideDeletions.placedBeside(id))
      .filter((placed) => placementSide(placed) === "before"),
  ].toSorted((left, right) => order(left.id) - order(right.id));
  const standing =
    endsContainer ||
    gap.some((placed) => {
      if (placesTable(placed)) return true;
      const { id } = placed;
      const stated = inputOrder[order(id)];
      return (
        stated !== undefined &&
        "blockId" in stated &&
        stated.blockId === blockId
      );
    });
  return standing ? gap.at(-1) : undefined;
};

type MovedPastDeletionOptions = {
  operation: BlockInsertion | TableInsertion;
  /** The paragraph right after the gap the insertion lands in. */
  next: ProjectedParagraph | undefined;
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
  besideDeletions: BesideDeletions;
  inputOrder: readonly FolioDocumentOperation[];
  preservesRangeOrder: (
    paragraph: ProjectedParagraph,
    after: PMNode,
  ) => boolean;
  /** Whether a deleted paragraph's mark stays for its section break. */
  keepsSectionMark: (paragraph: ProjectedParagraph) => boolean;
};

/**
 * The paragraph a direct insertion goes after instead: `next`, right after
 * the gap it lands in, which the batch deletes, when the blocks put before
 * that one go after it (`placedAfter`) from a paragraph put earlier in the
 * batch. Both sides of it are one gap once it goes, and its blocks keep the
 * batch's order there.
 */
const movedPastDeletion = ({
  operation,
  next,
  projection,
  noteReferences,
  besideDeletions,
  inputOrder,
  preservesRangeOrder,
  keepsSectionMark,
}: MovedPastDeletionOptions): ProjectedParagraph | undefined => {
  if (next === undefined || !besideDeletions.deleted.has(next.blockId))
    return undefined;
  const end = next.start - 1;
  const beside = besideDeletions.placedBeside(next.blockId);
  const order = (id: string) =>
    inputOrder.findIndex((other) => other.id === id);
  const first = beside.find(({ type }) => type === "insertBeforeBlock");
  if (first === undefined || order(first.id) > order(operation.id))
    return undefined;
  const after = projection.doc.resolve(
    positionAfter(next, projection.doc),
  ).nodeAfter;
  if (after === null) return undefined;
  const afterId: unknown =
    after.type.name === "paragraph" ? after.attrs["paraId"] : undefined;
  const options = { projection, noteReferences, besideDeletions };
  const followed =
    after.type.name === "paragraph" &&
    !tableLandsAfter({ paragraph: next, ...options });
  const before =
    blockWithItsTextBoxesBefore(projection.doc.resolve(end))?.node ?? null;
  return deletedParagraphPlacement({
    beside,
    lastBefore: lastPutBetween({
      besideDeletions,
      before: before?.attrs["paraId"],
      blockId: next.blockId,
      inputOrder,
    }),
    firstAfter: besideDeletions.firstBetween(next.blockId, afterId),
    tableBefore: before?.type.name === "table",
    tableAfter:
      after.type.name === "table" ||
      (typeof afterId === "string" &&
        tableLandsBeside({ blockId: afterId, side: "before", ...options })),
    after: followed ? "paragraph" : "block",
    keepsSectionMark: keepsSectionMark(next),
    preservesRangeOrder: () => preservesRangeOrder(next, after),
  }).type === "placedAfter"
    ? next
    : undefined;
};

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
  /** `BesideDeletions.blocksLandedEarlier`, where a gap before it stops. */
  landedEarlier?: ReadonlySet<number>;
  /** The insertion stays in the anchor's table cell (`staysInAnchorCell`). */
  staysInCell: boolean;
};

/**
 * Where the gap a block put before `boundary` lands in starts as the batch
 * runs (`insertionGap`): before the blocks right before it that accepting
 * removes whole, back to the last place among them an earlier operation of
 * the batch put a paragraph, which stays.
 */
const gapStartAsTheBatchRuns = (
  doc: PMNode,
  boundary: number,
  landed: ReadonlySet<number> | undefined,
): number => {
  let gap = insertionGap(doc, boundary, "before");
  for (const at of landed ?? []) if (at > gap && at <= boundary) gap = at;
  return gap;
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
  landedEarlier: ReadonlySet<number> | undefined,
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
    const gap = gapStartAsTheBatchRuns(projection.doc, boundary, landedEarlier);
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
  const neighbour = paragraphBeside(
    projection.doc.resolve(position),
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
 * A replacement can restore words to a paragraph pending deletion, just
 * as a separator can give it words before a join.
 */
const writesWords = (
  operation: FolioDocumentOperation,
): operation is FolioDocumentOperation & { blockId: string } =>
  (operation.type === "mergeBlockWithNext" &&
    (operation.separator ?? "") !== "") ||
  (operation.type === "replaceBlock" && operation.text !== "");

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

/**
 * Where a paragraph put after `paragraph` goes (`insertionAfterPendingBreak`):
 * right after it, or after the paragraph its pending join leaves, in every
 * mode, so a suggestion lands where the same tracked insertion does. A
 * paragraph the batch already put between the two ends the join there, as one
 * at a time (`endOfJoinAsTheBatchRuns`): it goes right after a `paragraph` with
 * words, which run into the earlier one, and after the earlier one where
 * `paragraph` has none and reads as one with it. Where the join leaves no words
 * (`wordsJoinedIntoNone`), an earlier block stands before `paragraph`, not
 * between the two, and the join after it is as it was.
 */
const placeAfter = ({
  paragraph,
  projection,
  noteReferences,
  landedEarlier,
  wordsWritten,
}: PlaceAfterOptions): BesidePendingJoin => {
  const read = {
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
    wordsWritten,
  };
  const landed = wordsJoinedIntoNone(read) === null ? landedEarlier : undefined;
  const rule = insertionAfterPendingBreak({
    ...read,
    ...joinBoundsAsTheBatchRuns(landed, paragraph.start - 1, projection.doc),
  });
  switch (rule.type) {
    case "afterParagraph":
      return besideAsItStands(paragraph);
    case "afterJoin": {
      const last = endOfJoinAsTheBatchRuns({
        join: { first: paragraph.start - 1, last: rule.survivor },
        landed,
        paragraphPos: paragraph.start - 1,
        doc: projection.doc,
      });
      if (last !== rule.survivor && rule.keepsWords)
        return besideAsItStands(paragraph);
      const end =
        projection.paragraphStartingAt(last) ??
        panic("A pending join lost its paragraph.");
      return besideAsItStands(end);
    }
    default: {
      const unreachable: never = rule;
      return unreachable;
    }
  }
};

type JoinAsTheBatchRunsOptions = {
  join: PendingJoinParagraphs;
  /** `BesidePendingJoinOptions.landedEarlier`. */
  landed: ReadonlySet<number> | undefined;
  /** Where the paragraph the block is put after starts. */
  paragraphPos: number;
  doc: PMNode;
};

/**
 * The last paragraph of a pending join as the batch reads it once its earlier
 * operations ran: a paragraph one of them puts between two paragraphs of the
 * join takes the words before it, ending the join there, as it does applied
 * one at a time. Where it starts is `joinBoundsAsTheBatchRuns`.
 */
const endOfJoinAsTheBatchRuns = ({
  join,
  landed,
  paragraphPos,
  doc,
}: JoinAsTheBatchRunsOptions): number => {
  if (landed === undefined || landed.size === 0) return join.last;
  const at = doc.resolve(join.first);
  let position = join.first;
  // Only paragraphs are ends of the join: a text box or a range boundary may
  // stand between two of them.
  let last = join.first;
  for (let index = at.index(); index < at.parent.childCount; index++) {
    const block = at.parent.child(index);
    const next = position + block.nodeSize;
    if (block.type.name === "paragraph") last = position;
    if (next > join.last) break;
    if (landed.has(next) && last >= paragraphPos) return last;
    position = next;
  }
  return join.last;
};

/**
 * Where a pending join through the paragraph at `paragraphPos` starts again
 * and ends as the batch runs (`PendingJoinBoundsOptions.startsFrom` and
 * `endsAt`): the nearest gaps at or before it and after it where an earlier
 * operation put a paragraph, among the blocks beside it. One put inside a
 * text box drawn between two paragraphs stands in no gap between them.
 */
const joinBoundsAsTheBatchRuns = (
  landed: ReadonlySet<number> | undefined,
  paragraphPos: number,
  doc: PMNode,
): { startsFrom: number | undefined; endsAt: number | undefined } => {
  let startsFrom: number | undefined;
  let endsAt: number | undefined;
  const $paragraph = doc.resolve(paragraphPos);
  for (const gap of landed ?? []) {
    if (!doc.resolve(gap).sameParent($paragraph)) continue;
    if (gap <= paragraphPos) {
      if (startsFrom === undefined || gap > startsFrom) startsFrom = gap;
    } else if (endsAt === undefined || gap < endsAt) endsAt = gap;
  }
  return { startsFrom, endsAt };
};

type BesidePendingJoinOptions = {
  side: "before" | "after";
  paragraph: ProjectedParagraph;
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
  /**
   * The block boundaries, in the document the batch read, where its earlier
   * operations put paragraphs: one between two paragraphs of the join ends
   * the join there as the batch runs (`joinBoundsAsTheBatchRuns`).
   */
  landedEarlier?: ReadonlySet<number>;
  /**
   * `BesideDeletions.wordsWrittenEarlier`: paragraphs that keep words as the
   * batch runs.
   */
  wordsWritten?: ReadonlySet<number>;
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

/**
 * Whether the blocks after `position` in its container are paragraphs that
 * hold nothing once accepted, each before the last with its break pending
 * deletion, and no section break among them, as the docx-core block deletion
 * reads a container's end.
 */
const followersGoOnAcceptance = (doc: PMNode, position: number): boolean => {
  const at = doc.resolve(position);
  const { parent } = at;
  let earlier: PMNode | null = null;
  for (let index = at.index(); index < parent.childCount; index += 1) {
    const block = parent.child(index);
    if (anchoredTextBoxId(block) !== undefined) continue;
    if (
      block.type.name !== "paragraph" ||
      block.attrs["_sectionProperties"] != null ||
      paragraphContentOf(block, "accepted") ||
      (earlier !== null && !goesWholeOnAcceptance(earlier))
    )
      return false;
    earlier = block;
  }
  return at.index() < parent.childCount;
};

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
  landedEarlier,
  wordsWritten,
}: BesidePendingJoinOptions): BesidePendingJoin => {
  const options = {
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
    wordsWritten,
  };
  const bounds = joinBoundsAsTheBatchRuns(
    landedEarlier,
    options.paragraphPos,
    projection.doc,
  );
  const join = pendingJoinParagraphs({ ...options, ...bounds });
  const at = (position: number) =>
    position === options.paragraphPos
      ? paragraph
      : projection.paragraphStartingAt(position);
  const end = at(join.last);
  const place = side === "after" ? end : at(join.first);
  if (place === undefined || end === undefined)
    return panic("A pending join lost its paragraph.");
  // An inserted paragraph can bound placement without lending any words.
  // Read its formatting from the named paragraph as the insertion runs,
  // when we can see whether the new survivor has content.
  const formattingSource =
    bounds.endsAt !== undefined &&
    side === "before" &&
    markGoesWhenAccepted(end.node.attrs["pPrMark"])
      ? paragraph
      : end;
  return { place, formattingSource };
};

/**
 * The paragraph a block put before `paragraph` goes after, where words run
 * through it into a mark that keeps none (`wordsJoinedIntoNone`).
 */
const pastWordlessJoin = ({
  paragraph,
  projection,
  noteReferences,
  wordsWritten,
}: PlaceAfterOptions): ProjectedParagraph | undefined => {
  const position = wordsJoinedIntoNone({
    doc: projection.doc,
    paragraphPos: paragraph.start - 1,
    noteReferences,
    wordsWritten,
  });
  return position === null
    ? undefined
    : (projection.paragraphStartingAt(position) ??
        panic("A pending join lost its paragraph."));
};

/**
 * Whose properties a block put before `named` copies where it goes after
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

/** Where a block lands: beside a paragraph, on a side, or beside none. */
type Landing = { blockId: string; side: "before" | "after" } | null;

/**
 * Where a block put beside the paragraph `operation` names lands, as the
 * batch reads it: after a paragraph, beside the one a pending join leaves
 * where the join reads the two as one (`placeAfter`, `besidePendingJoin`);
 * before one, the first the join takes in. A table, or a paragraph that asks
 * for `tablePlacement: "besideTable"`, put beside a cell's paragraph lands
 * beside the outermost table: after the paragraph before it, before the one
 * after it, or beside none. A batch reads what its blocks stand beside by it,
 * as they land.
 */
type LandingBesideOptions = {
  operation: BlockInsertion | TableInsertion;
  projection: CanonicalProjection;
  noteReferences: NoteReferenceLabels;
  /**
   * The paragraphs the batch deletes. Only a batch that deletes one reads a
   * cell's paragraph by its table, or a table put before a deleted one by
   * the paragraph before that.
   */
  deleted: ReadonlySet<string>;
  /**
   * The gaps paragraphs the batch's earlier operations put land in
   * (`BesidePendingJoinOptions.landedEarlier`): one put inside the pending
   * join a deleted paragraph is part of ends the join there.
   */
  landedEarlier: ReadonlySet<number>;
};

const landingBeside = ({
  operation,
  projection,
  noteReferences,
  deleted,
  landedEarlier,
}: LandingBesideOptions): Landing | undefined => {
  const paragraph = projection.paragraph(operation.blockId);
  if (paragraph === undefined) return undefined;
  const side = placementSide(operation);
  const idOf = (node: PMNode | null | undefined): unknown =>
    node?.type.name === "paragraph" ? node.attrs["paraId"] : undefined;
  const options = { paragraph, projection, noteReferences, landedEarlier };
  // Put before a paragraph the batch deletes, a table lands after the one
  // before it, which that gap is once the deletion goes: it no longer needs
  // the deleted paragraph standing when it runs. That is the one before the
  // pending join the paragraph is part of (`besidePendingJoin`).
  if (
    placesTable(operation) &&
    side === "before" &&
    deleted.has(operation.blockId)
  ) {
    const { place } = besidePendingJoin({ ...options, side });
    const previous = idOf(
      blockBeside(projection.doc.resolve(place.start - 1), "before")?.node,
    );
    if (typeof previous === "string" && !deleted.has(previous))
      return { blockId: previous, side: "after" };
  }
  const table = staysInAnchorCell({
    operation,
    doc: projection.doc,
    anchor: paragraph,
  })
    ? null
    : findOutermostTableBoundary(projection.doc, paragraph.start - 1);
  if (table !== null) {
    if (deleted.size === 0) return undefined;
    // Before the table, before the blocks right before it that accepting
    // removes whole (`insertionGap`), as a block put there lands.
    const $gap = projection.doc.resolve(
      side === "before"
        ? gapStartAsTheBatchRuns(projection.doc, table.before, landedEarlier)
        : table.after,
    );
    const before = idOf(blockBeside($gap, "before")?.node),
      after = idOf($gap.nodeAfter);
    if (side === "before" && typeof before === "string")
      return { blockId: before, side: "after" };
    return typeof after === "string"
      ? { blockId: after, side: "before" }
      : null;
  }
  const past = side === "before" ? pastWordlessJoin(options) : undefined;
  if (past !== undefined) return { blockId: past.blockId, side: "after" };
  const { place } =
    operation.type === "insertAfterBlock"
      ? placeAfter(options)
      : besidePendingJoin({ ...options, side });
  return { blockId: place.blockId, side };
};

/** `operation` named as it lands (`landingBeside`); by no paragraph, by none. */
const namedBeside = (
  operation: BlockInsertion | TableInsertion,
  landing: Landing,
): BlockInsertion | TableInsertion => {
  const { blockId, side } = landing ?? { blockId: "", side: "after" };
  if (!isBlockInsertion(operation))
    return { ...operation, blockId, position: side };
  return side === "after"
    ? { ...operation, type: "insertAfterBlock", blockId }
    : { ...operation, type: "insertBeforeBlock", blockId };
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
  landedEarlier,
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
          landedEarlier,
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
  const markDeleted = markGoesWhenAccepted(
    formattingSource.node.attrs["pPrMark"],
  );
  const startsFrom = markDeleted
    ? joinBoundsAsTheBatchRuns(
        landedEarlier,
        formattingSource.start - 1,
        projection.doc,
      ).startsFrom
    : undefined;
  const resolved = {
    intents,
    normalizations,
    from: position,
    to: position,
    ...(operation.inheritFormatting !== false
      ? {
          inheritsFrom: {
            blockId: formattingSource.blockId,
            position: formattingSource.start - 1,
            joinStart:
              startsFrom === undefined
                ? undefined
                : projection.paragraphStartingAt(startsFrom)?.blockId,
            markDeleted,
            followsAnchor:
              operation.type === "insertAfterBlock" &&
              formattingSource.blockId === paragraph.blockId,
            namesSource,
            paragraphs: paragraphsFrom,
          },
        }
      : {}),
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

/**
 * A tracked deletion of the paragraph that ends its block list, retiring the
 * break of the paragraph before it in `document`, the batch as it stands
 * when the deletion runs: an insertion the order ran first, right before the
 * deleted paragraph, is the paragraph whose break it retires, as deleting it
 * after that insertion does. Past paragraphs a pending deletion takes whole,
 * or range boundaries, the block deletion finds that break.
 */
const retiredBreakAsItRuns = (
  document: Document,
  story: OpStory,
  intents: readonly EditorIntent[],
): readonly EditorIntent[] => {
  return intents.map((intent) => {
    if (intent.type !== "replaceText") return intent;
    // A text box's paragraphs are named through the story drawing it.
    const here = locateParagraphThroughTextBoxes(
      document,
      story,
      intent.to.blockId,
    );
    if (here === undefined) return intent;
    const index = here.blocks
      .slice(0, here.index)
      .findLastIndex((block) => !isBlockBoundary(block));
    const before = here.blocks[index];
    if (
      before?.type !== "paragraph" ||
      before.paraId === undefined ||
      idKey(before.paraId) === idKey(intent.from.blockId)
    )
      return intent;
    const goesWhole =
      markGoesWhenAccepted(before.pPrMark) &&
      !paragraphHoldsContentOnceAccepted(before);
    if (goesWhole || index !== here.index - 1)
      return {
        type: "deleteParagraphs",
        story,
        blockIds: [intent.to.blockId],
      };
    return {
      ...intent,
      from: {
        story: intent.from.story,
        blockId: before.paraId,
        offset: paragraphLength(before),
      },
    };
  });
};

/**
 * A direct deletion's join with the paragraph before it, bound to the
 * paragraph before it in `document`, the batch as it stands when the
 * deletion runs: an insertion the order ran first, right before the deleted
 * paragraph, is the paragraph it joins, as deleting it after that insertion
 * joins it. A table the order put there instead leaves its container's last
 * paragraph no paragraph to join: it only loses its words, as deleting it
 * after that table does.
 */
const deletionIntentsAsItRuns = (
  document: Document,
  story: OpStory,
  intents: readonly EditorIntent[],
): readonly EditorIntent[] => {
  return intents.flatMap((intent): EditorIntent[] => {
    if (intent.type !== "joinParagraphs") return [intent];
    // A text box's paragraphs are named through the story drawing it.
    const here = locateParagraphThroughTextBoxes(
      document,
      story,
      intent.nextBlockId,
    );
    if (here === undefined) return [intent];
    const before = here.blocks[here.index - 1];
    if (before?.type === "table" && here.index === here.blocks.length - 1)
      return [];
    if (
      before?.type !== "paragraph" ||
      before.paraId === undefined ||
      idKey(before.paraId) === idKey(intent.blockId)
    )
      return [intent];
    return [{ ...intent, blockId: before.paraId }];
  });
};

/** The paragraph a direct deletion's lone block deletion names. */
const loneDeletedParagraph = (
  intents: readonly EditorIntent[],
): string | undefined => {
  const [deletion, ...rest] = intents;
  if (
    deletion?.type !== "deleteParagraphs" ||
    deletion.move === true ||
    rest.length > 0 ||
    deletion.blockIds.length !== 1
  )
    return undefined;
  return deletion.blockIds.at(0);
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

/**
 * A direct paragraph deletion as it runs in `document`: a paragraph the
 * batch's earlier operations left last in its container is deleted as a
 * final one is. It loses its words and joins the paragraph before it, which
 * keeps its identity and properties; with none before it, it only loses its
 * words, as the container keeps a paragraph.
 */
const finalDeletionIntentsAsItRuns = (
  document: Document,
  story: OpStory,
  intents: readonly EditorIntent[],
): readonly EditorIntent[] => {
  const blockId = loneDeletedParagraph(intents);
  if (blockId === undefined) return intents;
  const located = paragraphClearedAsItRuns(document, story, blockId);
  if (
    located === undefined ||
    located.here.index !== located.here.blocks.length - 1
  )
    return intents;
  const { here, cleared } = located;
  const before = here.blocks[here.index - 1];
  if (before?.type !== "paragraph" || before.paraId === undefined)
    return cleared;
  return [
    ...cleared,
    {
      type: "joinParagraphs",
      story,
      blockId: before.paraId,
      nextBlockId: blockId,
      survivor: SPLIT_HALVES.FIRST,
    },
  ];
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

type CollapsedRunStartIntentsAsItRunsOptions = {
  document: Document;
  story: OpStory;
  deletionSurvivorOf: ReadonlyMap<string, string>;
  intents: readonly EditorIntent[];
};

/**
 * A direct deletion of the first paragraph of a run the batch deletes back
 * to its container's start or another block, as it runs after the final
 * deletion collapsing the run joined that paragraph into the final one
 * (`collapsesRunStart`): its words, all the final paragraph then holds, go.
 */
const collapsedRunStartIntentsAsItRuns = ({
  document,
  story,
  deletionSurvivorOf,
  intents,
}: CollapsedRunStartIntentsAsItRunsOptions): readonly EditorIntent[] => {
  const blockId = loneDeletedParagraph(intents);
  if (blockId === undefined) return intents;
  const survivor = deletionSurvivorOf.get(idKey(blockId));
  if (
    survivor === undefined ||
    locateParagraphThroughTextBoxes(document, story, blockId) !== undefined
  )
    return intents;
  return (
    paragraphClearedAsItRuns(document, story, survivor)?.cleared ?? intents
  );
};

type FormattingIntentsAsItRunsOptions = {
  document: Document;
  story: OpStory;
  /** Each paragraph the batch joined away, to the one it now lives in. */
  survivorOf: ReadonlyMap<string, string>;
  /** Those of them whose words open the paragraph they now live in. */
  openingSurvivorOf: ReadonlyMap<string, string>;
  /**
   * Each paragraph a block deletion of the batch absorbed, such as the one
   * that takes the final mark of a deleted run ending its container, to the
   * one it now lives in. A join's absorbed half is not here: an insertion
   * beside it keeps its own place.
   */
  deletionSurvivorOf: ReadonlyMap<string, string>;
  intents: readonly EditorIntent[];
};

/**
 * Paragraph property edits, tables and paragraph insertions beside a
 * paragraph, bound to the paragraph as the batch stands when they run: one
 * an earlier operation joined away, such as the first half of a split whose
 * retraction joins it to the second, a paragraph a direct deletion of the
 * paragraphs after it joined into the last one, or a paragraph that took the
 * mark of the run a block deletion of the batch deleted after it, is edited,
 * or has its table or insertion beside it, in the paragraph that now holds
 * it; a join's absorbed half keeps its own place for an insertion, except
 * that a paragraph put before it goes before the paragraph its words open,
 * as a merge into the next paragraph leaves them. A table after it then
 * writes the empty paragraph the container ends with when that paragraph
 * ends its block list.
 */
const formattingIntentsAsItRuns = ({
  document,
  story,
  survivorOf,
  openingSurvivorOf,
  deletionSurvivorOf,
  intents,
}: FormattingIntentsAsItRunsOptions): readonly EditorIntent[] => {
  if (survivorOf.size === 0) return intents;
  // A text box's paragraphs are named through the story drawing it.
  const present = new Set(
    paragraphsThroughTextBoxes(document, story).map(({ paragraph }) =>
      idKey(paragraph.paraId ?? ""),
    ),
  );
  // The paragraph's start, in the paragraph that now holds it.
  const bound = (
    at: TextPosition,
    survivors: ReadonlyMap<string, string> = survivorOf,
  ): TextPosition => {
    const survivor = survivors.get(idKey(at.blockId));
    return survivor === undefined || present.has(idKey(at.blockId))
      ? at
      : { story: at.story, blockId: survivor, offset: 0 };
  };
  return intents.map((intent) => {
    switch (intent.type) {
      case "tableBlock": {
        const { operation } = intent;
        if (
          operation.type !== DOCUMENT_OP_TYPES.INSERT_TABLE ||
          operation.anchor !== "paragraph"
        )
          return intent;
        const { blockId } = bound({
          story: operation.story,
          blockId: operation.blockId,
          offset: 0,
        });
        if (blockId === operation.blockId) return intent;
        const here = locateParagraphThroughTextBoxes(document, story, blockId);
        const ends =
          here !== undefined && here.index === here.blocks.length - 1;
        return {
          ...intent,
          operation: {
            ...operation,
            blockId,
            ...(operation.side === "after" && ends
              ? { paragraphAfter: "empty" as const }
              : {}),
          },
        };
      }
      case "formatParagraph":
        return { ...intent, at: bound(intent.at) };
      case "setList":
        return {
          ...intent,
          items: intent.items.map((item) => ({ ...item, at: bound(item.at) })),
        };
      case "insertParagraphs": {
        const { at } = intent;
        if (at.type !== "before" && at.type !== "after") return intent;
        if (present.has(idKey(at.blockId))) return intent;
        const opening =
          at.type === "before"
            ? openingSurvivorOf.get(idKey(at.blockId))
            : undefined;
        if (opening !== undefined)
          return { ...intent, at: { type: "before", blockId: opening } };
        const { blockId } = bound(
          { story, blockId: at.blockId, offset: 0 },
          deletionSurvivorOf,
        );
        return blockId === at.blockId
          ? intent
          : { ...intent, at: { type: at.type, blockId } };
      }
      default:
        return intent;
    }
  });
};

type OpensSurvivorOptions = {
  /** The document before the operation that joined the paragraph away. */
  document: Document;
  story: OpStory;
  absorption: ParagraphAbsorption;
};

/**
 * Whether the absorbed paragraph's words open the survivor: it stood
 * before it in the same block list.
 */
const opensSurvivor = ({
  document,
  story,
  absorption: { absorbed, survivor },
}: OpensSurvivorOptions): boolean => {
  const gone = locateParagraphThroughTextBoxes(document, story, absorbed);
  const kept = locateParagraphThroughTextBoxes(document, story, survivor);
  return (
    gone !== undefined &&
    kept !== undefined &&
    gone.blocks === kept.blocks &&
    gone.index < kept.index
  );
};

type AddedMarkBeforeTableOptions = {
  document: Document;
  story: OpStory;
  blockId: string;
  author: string;
  intents: readonly EditorIntent[];
};

/**
 * A tracked deletion of a paragraph whose break is a pending insertion, in
 * any block list (a text box's or a cell's too), as the batch stands when it
 * runs. Right before a table, with another owner's break, or `author`'s own
 * before a table whose rows are all pending insertion, the block deletion
 * records the deletion beside that insertion and takes the words, so
 * accepting removes the paragraph as the direct deletion does. Taking the
 * words only, planned before a table, is stale once an insertion the order
 * ran first stands between them: the block deletion then joins the words to
 * that paragraph, as deleting it after that insertion does. Read as it runs,
 * it is the same whether that table, or that insertion, came before the batch
 * or from it.
 */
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

type TakenBackWholeOptions = {
  paragraph: BlockContent | undefined;
  author: string;
  suggestionId: string | undefined;
};

/**
 * Whether a tracked deletion of `paragraph` takes it back outright: the
 * deleting author's own insertion added its break and all its words, so
 * nothing of it stays pending, as nothing stays of a direct deletion.
 */
const takenBackWhole = ({
  paragraph,
  author,
  suggestionId,
}: TakenBackWholeOptions): boolean => {
  if (paragraph?.type !== "paragraph") return false;
  const owns = (info: {
    author?: string | undefined;
    suggestionId?: string | undefined;
  }) => info.author === author && info.suggestionId === suggestionId;
  return (
    paragraph.pPrMark?.kind === "ins" &&
    paragraph.pPrMark.deletion === undefined &&
    owns(paragraph.pPrMark.info) &&
    paragraph.content.every(
      (item) =>
        (item.type === "insertion" && owns(item.info)) ||
        isCommentAnchorCarrierType(item.type),
    )
  );
};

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
 * The paragraph before tables that `removed` names and that stand right
 * before `$pos` past range boundaries: once they go it stands right before,
 * so a deletion of the container's last paragraph there joins it. `null`
 * when no such table stands there.
 */
const paragraphPastTables = (
  $pos: ResolvedPos,
  removed: (table: PMNode) => boolean,
): PMNode | null => {
  let passed = false;
  for (let index = $pos.index() - 1; index >= 0; index -= 1) {
    const node = $pos.parent.child(index);
    if (standsBesideBlocks(node)) continue;
    if (node.type.name !== "table") {
      return passed && node.type.name === "paragraph" ? node : null;
    }
    if (!removed(node)) return null;
    passed = true;
  }
  return null;
};

/**
 * `paragraphPastTables` past tables pending deletion whole, every row of
 * them, or that the batch removes (`removedByBatch`):
 * accepting those deletions leaves it right before, so a tracked deletion of
 * the container's last paragraph there joins it, once they are accepted too.
 */
const paragraphPastPendingTables = (
  $pos: ResolvedPos,
  removedByBatch: (table: PMNode) => boolean = () => false,
): PMNode | null =>
  paragraphPastTables(
    $pos,
    (table) => pendingDeletionWhole(table) || removedByBatch(table),
  );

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

/**
 * Whether the pending join through the paragraph at `index` of `blocks`,
 * whose break is pending removal, runs words on: it is empty or keeps words
 * once accepted, or a paragraph before it whose break goes too keeps words, past the
 * range boundaries between them (`joinsIn`, `joinRunsWordsInto`). Read back
 * from after a paragraph, the join stops at a break `markJoinsOnFromBefore`
 * does not cross, as `joinedFromBefore` reads it.
 */
const joinRunsWordsOn = (
  { blocks, index }: { blocks: readonly BlockContent[]; index: number },
  notThereYet: (block: BlockContent) => boolean,
  joinStart: string | undefined,
): boolean => {
  for (let at = index; at >= 0; at -= 1) {
    const block = blocks[at];
    if (block === undefined || isBlockBoundary(block) || notThereYet(block))
      continue;
    if (block.type !== "paragraph") return false;
    if (at === index) {
      // An empty paragraph runs into the one its join leaves too.
      if (block.content.length === 0) return true;
    } else if (!markJoinsOnFromBefore(block.pPrMark, "paragraph")) return false;
    if (paragraphHoldsContentOnceAccepted(block)) return true;
    if (joinStart !== undefined && block.paraId === joinStart) return false;
  }
  return false;
};

type InsertedParagraphOrigin = {
  inputIndex: number;
  /** Original landing boundary, before execution coalesces adjacent gaps. */
  gap: number | undefined;
};

type InsertionIntentsAsItRunsOptions = {
  document: Document;
  story: OpStory;
  /** Each paragraph the batch joined away, to the one it now lives in. */
  survivorOf: ReadonlyMap<string, string>;
  insertedBy: ReadonlyMap<string, InsertedParagraphOrigin>;
  inputIndex: number;
  resolvedOperation: PreparedOperation;
  retiredOnto: string | undefined;
};

/**
 * The kept words before a deleted last paragraph the batch already put blocks
 * before: the last of those blocks took over the deleted break and gave that
 * paragraph its own properties, so a later block copies the words' instead.
 */
const wordsBeforeBatchInsertions = (
  {
    blocks,
    index,
    paragraph,
  }: { blocks: readonly BlockContent[]; index: number; paragraph: Paragraph },
  insertedBy: ReadonlyMap<string, InsertedParagraphOrigin>,
): Paragraph | undefined => {
  if (insertedBy.size === 0 || paragraphHoldsContentOnceAccepted(paragraph))
    return undefined;
  let passed = false;
  for (let at = index - 1; at >= 0; at -= 1) {
    const block = blocks[at];
    if (block !== undefined && isBlockBoundary(block)) continue;
    if (block?.type !== "paragraph") return undefined;
    const inserted =
      block.paraId !== undefined && insertedBy.has(idKey(block.paraId));
    if (passed) {
      if (!inserted) return block;
      continue;
    }
    if (!markGoesWhenAccepted(block.pPrMark)) return undefined;
    if (inserted) passed = true;
    else if (paragraphHoldsContentOnceAccepted(block)) return undefined;
  }
  return undefined;
};

/**
 * A block insertion's intents with the properties it copies read from
 * `document`, the batch as it stands when the insertion runs: an edit of
 * the copied paragraph the batch order runs first is in the copy, as the
 * legacy engine copies it, and a paragraph the batch joined away is copied
 * as the paragraph that now holds it.
 */
const insertionIntentsAsItRuns = ({
  document,
  story,
  survivorOf,
  insertedBy,
  inputIndex,
  resolvedOperation,
  retiredOnto,
}: InsertionIntentsAsItRunsOptions): readonly EditorIntent[] => {
  const { inheritsFrom } = resolvedOperation;
  const intents =
    retiredOnto === undefined
      ? resolvedOperation.intents
      : resolvedOperation.intents.map((intent) =>
          intent.type === "insertParagraphs"
            ? {
                ...intent,
                at: { type: "after" as const, blockId: retiredOnto },
              }
            : intent,
        );
  if (inheritsFrom === undefined) return intents;
  // A text box's paragraphs are named through the story drawing it.
  const locate = (blockId: string) =>
    locateParagraphThroughTextBoxes(document, story, blockId);
  const sourceId = retiredOnto ?? inheritsFrom.blockId;
  const survivor = survivorOf.get(idKey(sourceId));
  const at =
    locate(sourceId) ?? (survivor === undefined ? undefined : locate(survivor));
  if (at === undefined) return intents;
  const keptWords = wordsBeforeBatchInsertions(at, insertedBy);
  let source = keptWords ?? at.paragraph;
  // A pending deletion takes its formatting from the surviving paragraph in
  // this block list, past range boundaries standing between them, as the
  // join that accepting makes crosses them, and past paragraphs a later
  // operation put in. A table or wrapper ends the chain.
  if (
    keptWords === undefined &&
    (!inheritsFrom.followsAnchor ||
      (inheritsFrom.markDeleted && insertedBy.size > 0))
  ) {
    const producer = (block: BlockContent) =>
      block.type === "paragraph" && block.paraId !== undefined
        ? insertedBy.get(idKey(block.paraId))
        : undefined;
    const insertedLater = (block: BlockContent) =>
      (producer(block)?.inputIndex ?? inputIndex) > inputIndex;
    let index = at.index;
    let reached = source;
    // A later block that ran first can have taken over the break the join
    // runs through: for this one it still runs on, past that block.
    const brokenLater = () => {
      let taker: BlockContent | undefined;
      for (const block of at.blocks.slice(index + 1)) {
        if (isBlockBoundary(block)) continue;
        if (!insertedLater(block)) break;
        taker = block;
      }
      return taker?.type === "paragraph" && markGoesWhenAccepted(taker.pPrMark);
    };
    while (markGoesWhenAccepted(reached.pPrMark) || brokenLater()) {
      let next = at.blocks[++index];
      while (
        next !== undefined &&
        (isBlockBoundary(next) || insertedLater(next))
      )
        next = at.blocks[++index];
      if (next?.type !== "paragraph") break;
      // The execution order can group insertions after a run of empty
      // paragraphs. A block originally put before this anchor does not end
      // its forward join, even when it now stands just after the anchor.
      const gap = producer(next)?.gap;
      if (gap !== undefined && gap <= inheritsFrom.position) break;
      reached = next;
    }
    // Read where its own break was already pending removal, the copied
    // paragraph is the one its join leaves, or itself where that one kept no
    // words or no words join (`pendingJoinParagraphs`). As the batch runs, a
    // paragraph an earlier operation put in a join that runs words on, which
    // keeps words, is the one the join leaves now: the joined paragraph has
    // its properties.
    if (!inheritsFrom.markDeleted) source = reached;
    else if (
      reached !== source &&
      // An earlier insertion can become the survivor of the anchor's
      // pending join even when the anchor originally stood alone.
      (!inheritsFrom.followsAnchor ||
        (producer(reached) !== undefined &&
          // A joined paragraph between the named anchor and the inserted
          // survivor can keep words of its own. Only an insertion directly
          // after the named paragraph with words copies that paragraph.
          (!inheritsFrom.namesSource ||
            !paragraphHoldsContentOnceAccepted(source)))) &&
      paragraphHoldsContentOnceAccepted(reached) &&
      joinRunsWordsOn(at, insertedLater, inheritsFrom.joinStart)
    )
      source = reached;
  }
  const lent = lentFormatting({
    formatting: paragraphFormattingWithAuthoredIndentation(source),
    source,
    namesSource: inheritsFrom.namesSource && source === at.paragraph,
  });
  const copied: EditorIntent[] = [];
  for (const intent of intents)
    copied.push(
      intent.type === "insertParagraphs"
        ? Object.assign({}, intent, {
            paragraphs: inheritsFrom.paragraphs({
              formatting: lent,
              // `source` shares the block list `at` names.
              run: lentRunFormatting({
                paragraph: source,
                controls: at.controls,
              }),
            }),
          })
        : intent,
    );
  return copied;
};

type InsertionAnchor =
  | { type: "paragraph"; at: BlockInsertionPoint }
  | { type: "table"; at: BlockInsertionPoint }
  /**
   * The start of the block list holding the paragraph `at` names. Each
   * block put there goes ahead of those the batch put there before it, as
   * blocks put after one paragraph do, so it reads as `after` that start.
   */
  | { type: "containerStart"; at: { type: "after"; blockId: string } };

/**
 * A table-side anchor as the paragraph standing on that side of the outermost
 * table, as `blockInsertionPlace` names a paragraph's place there: before the
 * table is after the paragraph it follows, after it before the one after. A
 * group of insertions there then replays as one placed beside that paragraph
 * would, whichever of them names the table.
 */
const tableSideAsParagraph = (
  anchor: InsertionAnchor,
  projection: CanonicalProjection,
): InsertionAnchor => {
  if (anchor.type !== "table") return anchor;
  const paragraph = projection.paragraph(anchor.at.blockId);
  const table =
    paragraph === undefined
      ? null
      : findOutermostTableBoundary(projection.doc, paragraph.start - 1);
  if (table === null) return anchor;
  const after = anchor.at.type === "after";
  const neighbour = paragraphBeside(
    projection.doc.resolve(table[anchor.at.type]),
    anchor.at.type,
    projection,
  );
  return neighbour === undefined
    ? anchor
    : {
        type: "paragraph",
        at: { type: after ? "before" : "after", blockId: neighbour.blockId },
      };
};

/**
 * The anchor a group of insertions after a paragraph replays against: the
 * paragraph after it, when one follows, so each block goes before it in
 * batch order. Placed after the anchor itself, a later block would find an
 * earlier one between the anchor and that paragraph, and a tracked paragraph
 * put after an anchor whose mark is under review, with a table and no
 * paragraph after it, has no mark it can record its insertion on.
 */
type GapAnchorBeforeFollowerOptions = {
  anchor: InsertionAnchor;
  projection: CanonicalProjection;
  /** Whether a paragraph is gone, removed outright, when the blocks replay. */
  removed: (blockId: string) => boolean;
};

/**
 * An insertion after a paragraph, as one before the paragraph that follows
 * it. With no paragraph after it, or one the batch removes, which is gone by
 * the time the insertion replays, the anchor is kept: the blocks the batch
 * puts before the next paragraph it keeps come after these.
 */
const gapAnchorBeforeFollower = ({
  anchor,
  projection,
  removed,
}: GapAnchorBeforeFollowerOptions): InsertionAnchor => {
  if (anchor.type !== "paragraph" || anchor.at.type !== "after") return anchor;
  const paragraph = projection.paragraph(anchor.at.blockId);
  if (paragraph === undefined) return panic("An insertion lost its anchor.");
  const position = positionAfter(paragraph, projection.doc);
  const next = projection.doc.resolve(position).nodeAfter;
  // Before a table, after an anchor whose break is pending deletion, the
  // blocks replay before the table: a paragraph after the anchor would take
  // over its mark once another block of the gap stands there.
  if (
    next?.type.name === "table" &&
    isDeletedPPrMark(paragraph.node.attrs["pPrMark"])
  ) {
    const blockId = tableBlockAddress(projection, {
      table: next,
      tableStart: position + 1,
    });
    return blockId === undefined
      ? anchor
      : { type: "table", at: { type: "before", blockId } };
  }
  if (next?.type.name !== "paragraph") return anchor;
  const follower =
    projection.paragraphStartingAt(position) ??
    panic("An insertion lost its following paragraph.");
  return removed(follower.blockId)
    ? anchor
    : { type: "paragraph", at: { type: "before", blockId: follower.blockId } };
};

type InsertionGapOptions = {
  operation: FolioDocumentOperation;
  intents: readonly EditorIntent[];
  projection: CanonicalProjection;
  /** `BesidePendingJoinOptions.landedEarlier`, for the gap of a block put before. */
  landedEarlier?: ReadonlySet<number>;
};

/** The physical anchor and accepted source gap, before this batch inserts. */
const canonicalInsertionGap = ({
  landedEarlier,
  operation,
  intents,
  projection,
}: InsertionGapOptions) => {
  const intent = intents.at(0);
  let anchor: InsertionAnchor;
  if (intent?.type === "insertParagraphs") {
    switch (intent.at.type) {
      case "before":
      case "after":
        anchor = { type: "paragraph", at: intent.at };
        break;
      case "beforeTable":
      case "afterTable":
        anchor = {
          type: "table",
          at: {
            type: intent.at.type === "beforeTable" ? "before" : "after",
            blockId: intent.at.blockId,
          },
        };
        break;
      case "containerStart":
        anchor = {
          type: "containerStart",
          at: { type: "after", blockId: intent.at.blockId },
        };
        break;
      default: {
        const unreachable: never = intent.at;
        return unreachable;
      }
    }
  } else if (
    intent?.type === "tableBlock" &&
    intent.operation.type === DOCUMENT_OP_TYPES.INSERT_TABLE
  ) {
    const { anchor: type, side, blockId } = intent.operation;
    if (type === "containerStart")
      anchor = { type, at: { type: "after", blockId } };
    else if (type === undefined || side === undefined)
      return panic("A table insertion needs an anchor and side.");
    else anchor = { type, at: { type: side, blockId } };
  } else return undefined;
  const paragraph = projection.paragraph(anchor.at.blockId);
  if (paragraph === undefined)
    panic("A resolved insertion lost its source anchor.");
  const outer =
    anchor.type === "table"
      ? findOutermostTableBoundary(projection.doc, paragraph.start - 1)
      : null;
  if (anchor.type === "table" && outer === null)
    panic("A resolved table insertion lost its source table.");
  let boundary: number;
  if (anchor.type === "containerStart")
    boundary = projection.doc.resolve(paragraph.start - 1).start();
  else
    boundary =
      outer?.[anchor.at.type] ??
      (anchor.at.type === "after"
        ? positionAfter(paragraph, projection.doc)
        : paragraph.start - 1);
  if (!placesBlock(operation)) return undefined;
  const source = projection.paragraph(operation.blockId);
  if (source === undefined) panic("An insertion lost its source block.");
  // One that stays in its anchor's cell has the anchor's own gap, in the cell.
  const sourceTable = staysInAnchorCell({
    operation,
    doc: projection.doc,
    anchor: source,
  })
    ? null
    : findOutermostTableBoundary(projection.doc, source.start - 1);
  const blockSide = operation.type === "insertBeforeBlock" ? "before" : "after";
  const gapOf = (at: number, side: "before" | "after") => {
    if (side === "before")
      return {
        gap: gapStartAsTheBatchRuns(projection.doc, at, landedEarlier),
        landing: at,
      };
    const physical = insertionGap(projection.doc, at, side);
    const accepted = gapStartAsTheBatchRuns(
      projection.doc,
      physical,
      undefined,
    );
    if (accepted === physical) return { gap: physical, landing: physical };
    const asTheBatchRuns = gapStartAsTheBatchRuns(
      projection.doc,
      physical,
      landedEarlier,
    );
    if (asTheBatchRuns > accepted)
      return { gap: asTheBatchRuns, landing: physical };
    return { gap: physical, joinsGap: accepted, landing: physical };
  };
  const requestedSide = isBlockInsertion(operation)
    ? blockSide
    : (operation.position ?? "after");
  const requestedGap = gapOf(
    sourceTable === null ? boundary : sourceTable[requestedSide],
    sourceTable === null ? anchor.at.type : requestedSide,
  );
  return {
    anchor,
    boundary,
    // Lowering an insertion after a table to before its next paragraph
    // changes its physical anchor, not its accepted source gap. Before a
    // block, the gap stops where the placement does: at a paragraph an
    // earlier operation puts among the blocks accepting removes
    // (`gapStartAsTheBatchRuns`).
    ...requestedGap,
  };
};

type PlaceInsertionIntentsOptions = {
  intents: readonly EditorIntent[];
  anchor: InsertionAnchor;
  placement: "first" | "following";
};

/** Placement changes; authored formatting, lists and operation ownership stay put. */
const placeInsertionIntents = ({
  intents,
  anchor,
  placement,
}: PlaceInsertionIntentsOptions): readonly EditorIntent[] =>
  intents.map((intent) => {
    if (intent.type === "insertParagraphs") {
      switch (anchor.type) {
        case "paragraph":
          return { ...intent, at: anchor.at };
        case "table":
          return {
            ...intent,
            at: {
              type: anchor.at.type === "before" ? "beforeTable" : "afterTable",
              blockId: anchor.at.blockId,
            },
          };
        case "containerStart":
          return {
            ...intent,
            at: { type: "containerStart", blockId: anchor.at.blockId },
          };
        default: {
          const unreachable: never = anchor;
          return unreachable;
        }
      }
    }
    if (
      intent.type !== "tableBlock" ||
      intent.operation.type !== DOCUMENT_OP_TYPES.INSERT_TABLE
    )
      return intent;
    const { operation } = intent;
    if (anchor.type === "containerStart")
      return {
        type: "tableBlock",
        operation: {
          type: operation.type,
          story: operation.story,
          table: operation.table,
          blockId: anchor.at.blockId,
          anchor: "containerStart",
        },
      };
    if (anchor.type === "table")
      return {
        type: "tableBlock",
        operation: {
          type: operation.type,
          story: operation.story,
          table: operation.table,
          blockId: anchor.at.blockId,
          anchor: "table",
          side: anchor.at.type,
        },
      };
    return {
      type: "tableBlock",
      operation: {
        type: operation.type,
        story: operation.story,
        table: operation.table,
        blockId: anchor.at.blockId,
        anchor: "paragraph",
        side: anchor.at.type,
        ...(operation.anchor === "paragraph" &&
        operation.separated !== undefined
          ? { separated: operation.separated }
          : {}),
        paragraphAfter:
          placement === "first" && operation.anchor === "paragraph"
            ? (operation.paragraphAfter ?? "empty")
            : "none",
      },
    };
  });

type DroppedInsertionCarrierOptions = {
  admitted: readonly EditorIntent[];
  replayed: readonly EditorIntent[];
  ops: readonly DocumentOp[];
};

/** The table compiler emits its leading/trailing carriers before its table. */
const droppedInsertionCarrier = ({
  admitted,
  replayed,
  ops,
}: DroppedInsertionCarrierOptions) => {
  const before = admitted.at(0),
    after = replayed.at(0);
  if (
    before?.type !== "tableBlock" ||
    before.operation.type !== DOCUMENT_OP_TYPES.INSERT_TABLE ||
    before.operation.anchor !== "paragraph" ||
    before.operation.paragraphAfter === "none" ||
    after?.type !== "tableBlock" ||
    after.operation.type !== DOCUMENT_OP_TYPES.INSERT_TABLE ||
    after.operation.anchor !== "paragraph" ||
    after.operation.paragraphAfter !== "none"
  )
    return undefined;
  const insertion = ops.find(
    (op) => op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS,
  );
  const carrier = insertion?.blocks.at(-1);
  if (carrier?.type !== "paragraph" || carrier.paraId === undefined)
    panic("A compiled table lost its trailing carrier.");
  return carrier.paraId;
};

type MemberIdLeaseOptions = {
  lease: IdLease;
  siblings: readonly (readonly LeasedId[])[];
};

type ReplayOperation = {
  type: string;
  operation: FolioDocumentOperation;
  intents: readonly EditorIntent[];
};

const isPlainInsertion = ({
  type,
  operation,
  intents,
}: ReplayOperation): boolean => {
  const intent = intents.at(0);
  return (
    type === "plain" &&
    (operation.type === "insertBeforeBlock" ||
      operation.type === "insertAfterBlock") &&
    operation.moveId === undefined &&
    intents.length === 1 &&
    intent?.type === "insertParagraphs" &&
    intent.story === OP_STORIES.MAIN &&
    (intent.at.type === "before" || intent.at.type === "after") &&
    intent.move === undefined &&
    intent.newList === undefined &&
    intent.paragraphs.length === 1 &&
    intent.paragraphs.every(
      (paragraph) =>
        paragraph.sectionProperties === undefined &&
        paragraph.content.every(
          (node) =>
            node.type === "run" &&
            node.content.every(({ type: leaf }) => leaf === "text"),
        ),
    )
  );
};

/** A replay cannot spend identities admitted to another operation. */
const insertionMemberIdLease = ({
  lease,
  siblings,
}: MemberIdLeaseOptions): IdLease => {
  const blocks: IdBlock[] = [];
  for (const block of lease.blocks) {
    const excluded = siblings
      .flatMap((ids) =>
        ids
          .filter(
            ({ kind, id }) =>
              kind === block.kind && id >= block.start && id < block.end,
          )
          .map(({ id }) => id),
      )
      .toSorted((left, right) => left - right);
    let start = block.start;
    for (const id of excluded) {
      if (start < id) blocks.push({ kind: block.kind, start, end: id });
      start = id + 1;
    }
    if (start < block.end)
      blocks.push({ kind: block.kind, start, end: block.end });
  }
  return { blocks };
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
  /** `BesidePendingJoinOptions.landedEarlier`. */
  landedEarlier: ReadonlySet<number>;
  /** `BesideDeletions.blocksLandedEarlier`, where its gap stops. */
  blocksLandedEarlier: ReadonlySet<number>;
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
  landedEarlier,
  blocksLandedEarlier,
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
      const start = gapStartAsTheBatchRuns(
        projection.doc,
        outer.before,
        blocksLandedEarlier,
      );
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
    landedEarlier,
  });
  // A paragraph the batch already put right after `place` stands between
  // it and the table, holding its words once accepted, unless the words join
  // into a mark that keeps none: that paragraph then takes over the deleted
  // break (`wordsJoinedIntoNone`), which would run it into the table.
  const shieldedAt = (position: number) =>
    landedEarlier.has(position) &&
    wordsJoinedIntoNone({
      doc: projection.doc,
      paragraphPos: position,
      noteReferences,
    }) === null;
  const afterEarlier =
    side === "after" && shieldedAt(positionAfter(place, projection.doc));
  const $place = projection.doc.resolve(place.start - 1);
  const neighbour =
    side === "after"
      ? projection.doc.resolve(positionAfter(place, projection.doc)).nodeAfter
      : $place.nodeBefore;
  const gap =
    side === "after" ? place.start - 1 + place.node.nodeSize : place.start - 1;
  if (!afterEarlier && stopsPendingJoin(gap)) return pendingJoinRefusal();
  // Right after a paragraph whose break is pending deletion, accepting that
  // deletion would run the paragraph's words into the table's first cell;
  // one that goes whole leaves nothing of its own to run in, but passes on
  // the words of a paragraph joining into it.
  if (side === "after" && !afterEarlier && followsDeletedBreak(gap))
    return pendingBreakRefusal();
  // Put before `place`, the table follows the paragraph before it, whose
  // pending break runs its words into the table's first cell the same way,
  // unless a paragraph the batch already put in that gap stands between.
  if (side === "before" && !shieldedAt(gap) && followsDeletedBreak(gap))
    return pendingBreakRefusal();
  // A pending-deleted table is at the start of this accepted gap. Use its
  // before edge so a later insertion explicitly after it can stay there.
  if (side === "before") {
    const start = gapStartAsTheBatchRuns(
      projection.doc,
      gap,
      blocksLandedEarlier,
    );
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

/** A paragraph of the table's own that addresses a table edit, by its id. */
type KeptTableAddressOptions = {
  projection: CanonicalProjection;
  /** The table, row or cell the operation edits. */
  scope: PMNode;
  /** The position just before `scope`. */
  scopePosition: number;
  /** Paragraphs the batch deletes, which run before the table edit. */
  deleted: Pick<ReadonlySet<string>, "has">;
  /** Cells, by the position before them, the address may not stand in. */
  skipsCell?: (cellPosition: number) => boolean;
};

/**
 * The first paragraph standing directly in the cells of `scope` that the
 * batch keeps: a table, row or cell edit addressed by a paragraph the batch
 * deletes would find no paragraph once that deletion has run.
 */
const keptTableAddress = ({
  projection,
  scope,
  scopePosition,
  deleted,
  skipsCell = () => false,
}: KeptTableAddressOptions): string | undefined => {
  const cells: { cell: PMNode; position: number }[] = [];
  const collectCells = (row: PMNode, rowPosition: number) =>
    row.forEach((cell, offset) =>
      cells.push({ cell, position: rowPosition + 1 + offset }),
    );
  switch (scope.type.spec["tableRole"]) {
    case "cell":
      cells.push({ cell: scope, position: scopePosition });
      break;
    case "row":
      collectCells(scope, scopePosition);
      break;
    default:
      scope.forEach((row, offset) => {
        if (row.type.spec["tableRole"] === "row")
          collectCells(row, scopePosition + 1 + offset);
      });
  }
  // Each paragraph's first content position, in document order.
  const starts: number[] = [];
  for (const { cell, position } of cells) {
    if (skipsCell(position)) continue;
    cell.forEach((child, childOffset) => {
      if (child.type.name === "paragraph")
        starts.push(position + 1 + childOffset + 1);
    });
  }
  for (const start of starts) {
    const addressed = projection.addressAt(start);
    if (addressed.isOk() && !deleted.has(addressed.value.blockId))
      return addressed.value.blockId;
  }
  return undefined;
};

type TableIntentsAsItRunsOptions = {
  /** The batch as it stands when the operation runs. */
  document: Document;
  story: OpStory;
  /** The document as the batch read it. */
  projection: CanonicalProjection;
  plan: CanonicalBatchPlan;
  intents: readonly EditorIntent[];
};

/**
 * A table edit's intents, addressed by a paragraph that stands when it runs:
 * an earlier operation of the batch may have removed the one it was addressed
 * by, with the column or cell holding it. Any other paragraph of the table as
 * the batch read it names the same table; one a column deletion removes
 * itself only where no other stands.
 */
const tableIntentsAsItRuns = ({
  document,
  story,
  projection,
  plan: { address },
  intents,
}: TableIntentsAsItRunsOptions): readonly EditorIntent[] => {
  if (address.type !== "column" && address.type !== "cell") return intents;
  const stands = (blockId: string): boolean =>
    locateParagraphThroughTextBoxes(document, story, blockId) !== undefined;
  return intents.map((intent): EditorIntent => {
    if (
      intent.type !== "table" &&
      (intent.type !== "tableBlock" ||
        intent.operation.type !== DOCUMENT_OP_TYPES.DELETE_TABLE)
    )
      return intent;
    // A cell patch cannot be retargeted to a different cell of the table.
    const { type, operation } = intent;
    if (
      operation.type === DOCUMENT_OP_TYPES.SET_CELL_PROPS ||
      stands(operation.blockId)
    )
      return intent;
    const table = projection.doc.nodeAt(address.tablePosition);
    if (table === null) return intent;
    const map = TableMap.get(table);
    const standing = (
      skipsCell?: KeptTableAddressOptions["skipsCell"],
    ): string | undefined =>
      keptTableAddress({
        projection,
        scope: table,
        scopePosition: address.tablePosition,
        deleted: { has: (blockId) => !stands(blockId) },
        ...(skipsCell === undefined ? {} : { skipsCell }),
      });
    if (type === "tableBlock") {
      const blockId = standing();
      return blockId === undefined
        ? intent
        : { ...intent, operation: { ...intent.operation, blockId } };
    }
    const blockId =
      operation.type === DOCUMENT_OP_TYPES.DELETE_COLUMN &&
      address.type === "column"
        ? (standing((cellPosition) => {
            const rect = map.findCell(cellPosition - address.tablePosition - 1);
            return (
              rect.left <= address.columnIndex &&
              address.columnIndex < rect.right
            );
          }) ?? standing())
        : standing();
    return blockId === undefined
      ? intent
      : { ...intent, operation: { ...operation, blockId } };
  });
};

const tableBlockAddress = (
  projection: CanonicalProjection,
  row: { table: PMNode; tableStart: number },
  deleted: ReadonlySet<string> = new Set(),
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
  if (addressed === undefined || addressed.isErr()) return undefined;
  return deleted.has(addressed.value.blockId)
    ? (keptTableAddress({
        projection,
        scope: row.table,
        scopePosition: row.tableStart - 1,
        deleted,
      }) ?? addressed.value.blockId)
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
  /** Paragraphs the batch deletes, which no table edit may be addressed by. */
  deleted: ReadonlySet<string>;
  /** The row a new row copies, when the batch hands one for this operation. */
  template: PMNode | undefined;
  /**
   * The document's styles, which a new row's runs are read against: a run
   * formatting mark the paragraph's style already gives is not the run's own.
   */
  styles: () => StyleEngine;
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
  deleted,
  template,
  styles,
}: ResolveTableStructureOptions) => {
  const { doc } = projection;
  const blockFrom = paragraph.start - 1;
  const row = findEnclosingTableRow(doc, blockFrom);
  if (row === null) return notInTable();
  const scopeOf = (scope: "cell" | "row" | "table") => {
    switch (scope) {
      case "table":
        return { scope: row.table, scopePosition: row.tablePosition };
      case "row":
        return {
          scope: row.table.child(row.rowIndex),
          scopePosition: row.rowPosition,
        };
      case "cell": {
        const cell = findEnclosingTableCell(doc, blockFrom);
        const node = cell === null ? null : doc.nodeAt(cell.cellPosition);
        return cell === null || node === null
          ? undefined
          : { scope: node, scopePosition: cell.cellPosition };
      }
      default: {
        const unreachable: never = scope;
        return unreachable;
      }
    }
  };
  /** The operation's own paragraph, unless the batch deletes it first. */
  const keptAddress = (scope: "cell" | "row" | "table") => {
    if (!deleted.has(paragraph.blockId)) return paragraph.blockId;
    const within = scopeOf(scope);
    return (
      (within && keptTableAddress({ projection, ...within, deleted })) ??
      paragraph.blockId
    );
  };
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
            blockId: keptAddress("table"),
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
            blockId: keptAddress("row"),
          },
        },
        // The whole row: an edit inside it in the same batch overlaps.
        row.rowPosition,
        row.rowPosition + row.table.child(row.rowIndex).nodeSize,
      );
    case "deleteTableColumn": {
      const cell = findEnclosingTableCell(doc, blockFrom);
      if (cell === null) return notInTable();
      const map = TableMap.get(row.table);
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
              blockId: keptAddress("table"),
            },
          },
          table.from,
          table.to,
        );
      const column = {
        left: cell.leftColumnIndex,
        right: cell.leftColumnIndex + 1,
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
      const address = addressed.value;
      const blockId = deleted.has(address.blockId)
        ? (keptTableAddress({
            projection,
            scope: row.table,
            scopePosition: row.tablePosition,
            deleted,
            skipsCell: (cellPosition) => {
              const rect = map.findCell(cellPosition - row.tableStart);
              return rect.left >= column.left && rect.right <= column.right;
            },
          }) ?? address.blockId)
        : address.blockId;
      return resolved(
        {
          type: "table",
          operation: {
            type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
            story,
            blockId,
            column: cell.leftColumnIndex,
          },
        },
        table.from,
        table.to,
      );
    }
    case "insertTableColumn": {
      const insertion = findTableColumnInsertion({
        doc,
        blockFrom,
        position: operation.position ?? "after",
      });
      if (insertion === null) return notInTable();
      const columnCount = operation.columnCount ?? 1;
      const overflow = describeUnplacedCellTexts({
        cellTexts: operation.cellTexts,
        capacity:
          getInsertedPhysicalColumnRows(
            TableMap.get(row.table),
            row.table,
            insertion.columnIndex,
          ).length * columnCount,
        target: "column",
      });
      if (overflow !== null) return refusal("payloadDoesNotFit", overflow);
      const blockId = tableBlockAddress(projection, row, deleted);
      if (blockId === undefined)
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      const intent: EditorIntent = {
        type: "table",
        operation: {
          type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
          story,
          blockId,
          column: insertion.columnIndex,
          // The neighbour's width, as the legacy engine gives it; a table
          // that states no grid keeps none, whatever the width.
          width: insertedColumnWidth(row.table, insertion.columnIndex) ?? 1,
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
      const blockId = tableBlockAddress(projection, row, deleted);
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
            blockId: keptAddress("cell"),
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
      const inserted = standaloneTableRowsFromProseMirror(table, styles())[
        index
      ];
      if (inserted === undefined)
        return refusal("unsupportedBlock", undefined, INTERNAL);
      const {
        structuralChange: _structuralChange,
        propertyChanges: _propertyChanges,
        ...plain
      } = inserted;
      return resolved(
        {
          type: "tableRow",
          operation: {
            type: DOCUMENT_OP_TYPES.INSERT_ROW,
            story,
            blockId: keptAddress("row"),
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
 * A line's text with each tab and line break as the element it is; CRLF, CR
 * and LF are each one line break.
 */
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
  paragraph: NonNullable<ReturnType<CanonicalProjection["paragraph"]>>;
  projection: CanonicalProjection;
  projectionStory: OpStory;
  doc: PMNode;
  tracked: boolean;
  /** Whether the tracked deletion is a suggestion. */
  suggested: boolean;
  /**
   * Whether the batch inserts a paragraph beside this one, which no
   * paragraph follows: the insertion applies first, and the deletion then
   * finds this paragraph by identity.
   */
  gainsFollower: boolean;
  /**
   * Whether this paragraph stands between two tables once the batch's blocks
   * land (`deletedParagraphPlacement`): the deletion takes its words only.
   */
  keepsTablesApart: boolean;
  /**
   * Whether the batch puts a table right before this paragraph, which then
   * follows the table rather than the paragraph before it.
   */
  followsInsertedTable: boolean;
  /**
   * Whether this paragraph ends a section right before a table or a content
   * control the batch keeps, its mark then staying with the break on it.
   */
  keepsSectionMark: boolean;
  /**
   * Whether a paragraph the batch inserts stands right before this one when
   * its deletion runs.
   */
  followsInsertedParagraph: boolean;
  /**
   * Whether the batch puts a table right after this paragraph, which then
   * stands before the table when this deletion runs.
   */
  precedesInsertedTable: boolean;
  /**
   * Whether either physical neighbour is a table the batch removes.
   */
  bordersRemovedTable: boolean;
  /**
   * Whether the block right after it is a table the batch removes, so the
   * paragraph after that table is the one it stands before once both go.
   */
  precedesRemovedTable: boolean;
  /**
   * Whether the batch removes `table` whole, deleting it or every row: a
   * container's final paragraph's deletion runs once it is gone, or pending
   * deletion.
   */
  batchRemovesTable: (table: PMNode) => boolean;
  /**
   * Whether the batch inserts a paragraph after the paragraph before this
   * one, which then stands between them when this deletion runs.
   */
  previousGainsFollower: boolean;
  /** The block before this paragraph and any preceding pending whole deletions. */
  blockBeforeJoin: PMNode | null;
  /**
   * Whether, tracked, only paragraphs that pending deletions already take
   * follow this one, so that it ends its container once accepted.
   */
  endsOnceAccepted: boolean;
  /**
   * Whether the batch puts a paragraph after the table before this one,
   * which then stands between them when this deletion runs.
   */
  tableBeforeGainsFollower: boolean;
  /** The run of paragraphs right before this one the batch deletes. */
  deletedRun: DeletedRun;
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
type VerifiedOperation = Parameters<PublicOperationStaging["append"]>[0];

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
  verifyOperation?: PublicOperationStaging["apply"];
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

const compilePublicIntents = ({
  document,
  intents,
  mode,
  author,
  date,
  suggestionId,
  nextRevisionId,
  allocate,
  reservedBlockIds,
  idLease,
  paragraphAllocationLease,
  allocations: admittedAllocations,
  verifyOperation,
  story,
}: CompilePublicIntentsOptions) => {
  // Each application below settles at its own end: each is its own batch.
  const batches: (readonly DocumentOp[])[] = [];
  const recorded: RecordedRevisionIds[] = [];
  let verifiedOperation: VerifiedOperation | undefined;
  const absorbed: ParagraphAbsorption[] = [];
  const source = document;
  // The changes pending joins of earlier operations of the batch own, under
  // this operation's stamp. The compiler refuses a fold into a join's change
  // from another stamp, as one at a time; stamped alike, it would take these
  // over, so an intent that changes or drops one is refused here. Only
  // intents that set, join, split or delete paragraphs reach those changes.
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
    const [only] = compiled.value.ops;
    const verified =
      verifyOperation !== undefined &&
      intents.length === 1 &&
      compiled.value.ops.length === 1 &&
      ((sourceIntent.type === "insertParagraphs" &&
        only?.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS) ||
        (sourceIntent.type === "replaceText" &&
          (only?.type === DOCUMENT_OP_TYPES.INSERT_CONTENT ||
            only?.type === DOCUMENT_OP_TYPES.INSERT_TEXT)))
        ? verifyOperation(document, only)
        : undefined;
    let applied: VerifiedOperation;
    if (verified === undefined) {
      const unverified = applyDocumentOps(document, compiled.value.ops);
      if (unverified.isErr()) return Result.err(unverified.error);
      absorbed.push(...(unverified.value.touched.absorbed ?? []));
      applied = unverified.value;
    } else {
      // A verified operation inserts blocks or text: it absorbs no paragraph.
      if (verified.isErr()) return Result.err(verified.error);
      verifiedOperation = verified.value;
      applied = verified.value;
    }
    // An intent the document already satisfies is a no-op.
    if (applied.document === document) continue;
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
      const noted = applyDocumentOps(after, notes.ops);
      if (noted.isErr()) return Result.err(noted.error);
      // The staged operation no longer holds the whole edit.
      verifiedOperation = undefined;
      after = noted.value.document;
      appliedRevisions.push(...notes.revisions);
    }
    document = after;
    const now =
      standing.length === 0 ? undefined : propertyChangesById(after, story);
    if (
      now !== undefined &&
      standing.some(([id, change]) => JSON.stringify(now.get(id)) !== change)
    )
      return Result.err(
        new DocumentOpRefusal({
          reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_PARAGRAPH_PROPERTY_CHANGE,
          message:
            "Resolve the pending join before changing paragraph properties.",
          opType: undefined,
        }),
      );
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
    verifiedOperation,
    absorbed,
  });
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

type BatchPropertyRefusalOptions = {
  document: Document;
  story: OpStory;
  operation: FolioDocumentOperation;
};

/** Recheck the native property boundary after earlier operations of this batch. */
const batchPropertyRefusal = ({
  document,
  story,
  operation,
}: BatchPropertyRefusalOptions) => {
  switch (operation.type) {
    case "setBlockParagraphProperties":
      break;
    case "replaceBlock":
      if (operation.styleId === undefined) return undefined;
      break;
    default:
      return undefined;
  }
  const paragraph = paragraphsThroughTextBoxes(document, story).find(
    (entry) => entry.paragraph.paraId === operation.blockId,
  )?.paragraph;
  if (
    operation.type === "replaceBlock" &&
    operation.styleId === (paragraph?.formatting?.styleId ?? null)
  )
    return undefined;
  return pendingParagraphPropertiesRefusal(paragraph?.pPrMark);
};

type MapColumnDeletionIntentsOptions = {
  intents: readonly EditorIntent[];
  columnIndex: number;
  /** Columns the batch inserted in the gap before the deleted one. */
  inserted: number;
  /** Columns the batch inserted in the gap after it. */
  insertedAfter: number;
};

/**
 * The native column applier uses the same successful same-gap insertion
 * count; a column inserted on either side keeps a one-column table standing.
 */
const mapColumnDeletionIntents = ({
  intents,
  columnIndex,
  inserted,
  insertedAfter,
}: MapColumnDeletionIntentsOptions): readonly EditorIntent[] => {
  if (inserted === 0 && insertedAfter === 0) return intents;
  return intents.map((intent): EditorIntent => {
    if (
      intent.type === "table" &&
      intent.operation.type === DOCUMENT_OP_TYPES.DELETE_COLUMN
    )
      return inserted === 0
        ? intent
        : {
            type: "table",
            operation: { ...intent.operation, column: columnIndex + inserted },
          };
    // A source table with one column no longer disappears after the batch
    // inserts beside that column: remove the original column, keeping the new.
    if (
      intent.type === "tableBlock" &&
      intent.operation.type === DOCUMENT_OP_TYPES.DELETE_TABLE
    )
      return {
        type: "table",
        operation: {
          type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
          story: intent.operation.story,
          blockId: intent.operation.blockId,
          column: columnIndex + inserted,
        },
      };
    return intent;
  });
};

type ResolveCanonicalPublicOperationOptions = {
  operation: FolioDocumentOperation;
  /** A table-side insertion's request before its placement was redirected. */
  requestedInsertion?: BlockInsertion;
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
  /** The blocks the batch deletes, and those it inserts beside. */
  besideDeletions: BesideDeletions;
  /** The comments the batch adds, which stand before its edits run. */
  batchComments: readonly BatchCommentOperation[];
  /** Live projection when running in listed order; defaults to session projection. */
  liveProjection?: CanonicalProjection;
  /** Live document when running in listed order; defaults to session document. */
  liveDocument?: Document;
  /** Cached note references for `liveProjection.doc`. */
  liveNoteReferences?: NoteReferenceLabels;
  /** Live reserved block ids including ids minted earlier in the batch. */
  liveReservedBlockIds?: ReadonlySet<string>;
  /** True when snapshot anchor and content-hash preconditions were already verified at bind time. */
  skipSnapshotCheck?: boolean;
};

type BatchCommentOperation = Extract<
  FolioDocumentOperation,
  { type: "commentOnBlock" | "commentOnRange" }
>;

type CleanTextSpan = { start: number; end: number };

/**
 * The words of `blockId` the batch's comments cover, in its clean text: a
 * batch's comments run before its edits, so an edit there meets them as it
 * meets the comments the paragraph already holds. A comment whose target no
 * longer matches covers nothing; its own resolution refuses it.
 */
const batchCommentSpans = (
  comments: readonly BatchCommentOperation[],
  blockId: string,
  text: string,
): CleanTextSpan[] =>
  comments.flatMap((comment): CleanTextSpan[] => {
    switch (comment.type) {
      case "commentOnRange": {
        const { range } = comment;
        return range.blockId === blockId &&
          hashFolioAIBlockText(
            text.slice(range.startOffset, range.endOffset),
          ) === range.selectedTextHash
          ? [{ start: range.startOffset, end: range.endOffset }]
          : [];
      }
      case "commentOnBlock": {
        if (comment.blockId !== blockId) return [];
        if (comment.quote === undefined)
          return [{ start: 0, end: text.length }];
        const start = text.indexOf(comment.quote);
        return start < 0 || comment.quote === ""
          ? []
          : [{ start, end: start + comment.quote.length }];
      }
      default: {
        const unreachable: never = comment;
        return unreachable;
      }
    }
  });

type BesideDeletions = {
  deleted: ReadonlySet<string>;
  insertedBeside: ReadonlySet<string>;
  /**
   * The blocks the batch puts a table after, those it puts one before, and
   * the paragraphs naming the tables it deletes. Row deletions are keyed
   * by the exact source table whose own rows they remove.
   */
  tables: {
    after: ReadonlySet<string>;
    before: ReadonlySet<string>;
    deleted: ReadonlySet<string>;
    deletedRows: ReadonlyMap<PMNode, ReadonlySet<number>>;
  };
  /** The blocks the batch puts a paragraph after. */
  paragraphsAfter: ReadonlySet<string>;
  /**
   * The block boundaries where the operations before this one, in input
   * order, put a paragraph (`BesidePendingJoinOptions.landedEarlier`).
   */
  landedEarlier: (operationId: string) => ReadonlySet<number>;
  /**
   * Those where they put a paragraph or a table: a block put before a block
   * stops its gap there, as it does one at a time (`gapStartAsTheBatchRuns`).
   */
  blocksLandedEarlier: (operationId: string) => ReadonlySet<number>;
  /**
   * Where paragraphs start that the operations before this one, in input
   * order, write a merge's separator into: one whose words are all pending
   * deletion, or that has none, keeps words as the batch runs, and a pending
   * join reads it so (`PendingJoinBoundsOptions.wordsWritten`).
   */
  wordsWrittenEarlier: (operationId: string) => ReadonlySet<number>;
  /** The first insertion in the gap between adjacent blocks, in input order. */
  firstBetween: (
    before: string,
    after: unknown,
  ) => BlockInsertion | TableInsertion | undefined;
  /** The insertions that put a block beside `blockId`, in input order. */
  placedBeside: (
    blockId: string,
  ) => readonly (BlockInsertion | TableInsertion)[];
};

/**
 * Whether a table follows a run of paragraphs that go whole, read from
 * each paragraph of the run (`tableOrOneBefore`) in each admission mode.
 */
const deletedRunFollowers = new WeakMap<
  BesideDeletions,
  Map<string, boolean>
>();
const trackedRunFollowers = new WeakMap<
  BesideDeletions,
  Map<string, boolean>
>();

const deletedRunFollowersOf = (
  besideDeletions: BesideDeletions,
  tracked: boolean,
): Map<string, boolean> => {
  // Independent retries reuse their empty context across documents.
  if (besideDeletions === NO_BESIDE_DELETIONS) return new Map();
  const cache = tracked ? trackedRunFollowers : deletedRunFollowers;
  const known = cache.get(besideDeletions);
  if (known !== undefined) return known;
  const created = new Map<string, boolean>();
  cache.set(besideDeletions, created);
  return created;
};

type DeletedRunBeforeOptions = {
  doc: PMNode;
  /** Where the content of the paragraph whose run this is starts. */
  paragraphStart: number;
  besideDeletions: BesideDeletions;
  /**
   * Tracked, a paragraph a pending deletion already takes whole stands in
   * the run, as accepting leaves it gone.
   */
  tracked: boolean;
  /** Whether a block the batch puts before the run reads `bounded`. */
  bounds?: boolean;
  /**
   * Whether a table before the run is gone once the batch, or the pending
   * deletion it carries, is accepted; none is by default.
   */
  tableGoesWithBatch?: (table: PMNode) => boolean;
  /**
   * Whether paragraphs a pending deletion takes whole, which the run follows,
   * stand from `paragraphStart` on.
   */
  goneAfter?: boolean;
};

/**
 * The paragraphs right before a container's final paragraph that the batch
 * deletes, as `finalBreakCarrier` reads them, or, tracked, `bounded`: a
 * block the batch inserts stands right before them once it runs (after the
 * kept paragraph before them, or before the first of them). The deletion is
 * claimed from `claimFrom`, before that insertion and the run's deletions,
 * so it runs after them and retires the break before the run as it stands.
 * `pastTables`: before the run, or before paragraphs a pending deletion takes
 * whole, stand tables that go with the batch, and before them the paragraph
 * at `claimFrom`, which the deletion meets once they are gone.
 */
type DeletedRun =
  | { type: FinalBreakCarrier<unknown>["type"] }
  | { type: "bounded" | "pastTables"; claimFrom: number };

/** Whether the batch deletes none of the paragraphs right before. */
const noDeletedRunBefore = ({ type }: DeletedRun): boolean => {
  switch (type) {
    case "none":
      return true;
    case "kept":
    case "runStart":
    case "bounded":
    case "pastTables":
      return false;
    default: {
      const unreachable: never = type;
      return unreachable;
    }
  }
};

/** Whether the batch puts a block right beside the paragraph `id` names. */
const putsBlockBeside = (
  { insertedBeside, paragraphsAfter, tables }: BesideDeletions,
  id: string,
): boolean =>
  insertedBeside.has(id) ||
  paragraphsAfter.has(id) ||
  tables.before.has(id) ||
  tables.after.has(id);

/**
 * The paragraphs right before the one starting at `paragraphStart` that the
 * batch deletes, putting nothing beside them, as `finalBreakCarrier` reads
 * them: `kept` when a paragraph the batch keeps precedes them, `runStart`
 * when they reach back to the container's start or another block, `none`
 * when the batch keeps the paragraph right before it.
 */
const deletedRunBefore = ({
  doc,
  paragraphStart,
  besideDeletions,
  tracked,
  bounds = tracked,
  tableGoesWithBatch = () => false,
  goneAfter = false,
}: DeletedRunBeforeOptions): DeletedRun => {
  const at = doc.resolve(paragraphStart - 1);
  let deleted = 0;
  let passedGone = goneAfter;
  let passedTable = false;
  let position = paragraphStart - 1;
  for (let index = at.index() - 1; index >= 0; index--) {
    const previous = at.parent.child(index);
    position -= previous.nodeSize;
    if (standsBesideBlocks(previous)) continue;
    // Right before the paragraph, such a table leaves no run.
    if (
      previous.type.name === "table" &&
      (deleted > 0 || passedGone) &&
      tableGoesWithBatch(previous)
    ) {
      passedTable = true;
      continue;
    }
    if (previous.type.name !== "paragraph") break;
    if (tracked && goesWholeOnAcceptance(previous)) {
      passedGone = true;
      continue;
    }
    const id: unknown = previous.attrs["paraId"];
    if (passedTable) {
      if (typeof id !== "string" || putsBlockBeside(besideDeletions, id)) break;
      if (!besideDeletions.deleted.has(id))
        return { type: "pastTables", claimFrom: position + 1 };
      continue;
    }
    if (typeof id !== "string")
      return { type: deleted === 0 ? "none" : "kept" };
    const blockAfter =
      besideDeletions.paragraphsAfter.has(id) ||
      besideDeletions.tables.after.has(id);
    // A block the batch puts after the kept paragraph stands between it and
    // the run instead: the break the deletion retires is that block's.
    if (!besideDeletions.deleted.has(id) && blockAfter)
      return bounds && deleted > 0
        ? { type: "bounded", claimFrom: position + 1 }
        : { type: "none" };
    // So does one the batch puts before the first paragraph of the run.
    const blockBefore =
      !blockAfter &&
      (besideDeletions.insertedBeside.has(id) ||
        besideDeletions.tables.before.has(id));
    if (bounds && besideDeletions.deleted.has(id) && blockBefore)
      return { type: "bounded", claimFrom: position };
    if (
      !besideDeletions.deleted.has(id) ||
      besideDeletions.insertedBeside.has(id) ||
      besideDeletions.tables.after.has(id) ||
      besideDeletions.tables.before.has(id)
    )
      return { type: deleted === 0 ? "none" : "kept" };
    deleted += 1;
  }
  return { type: deleted === 0 ? "none" : "runStart" };
};

/** The ids of the paragraphs `block` holds, at any depth. */
const paragraphIdsIn = (block: PMNode): string[] => {
  const ids: string[] = [];
  block.descendants((node) => {
    const id: unknown = node.attrs["paraId"];
    if (node.type.name === "paragraph" && typeof id === "string") ids.push(id);
    return node.type.name !== "paragraph";
  });
  return ids;
};

/**
 * The ids of the paragraphs a table's own cells hold, which name it: a
 * nested table's paragraphs name that one instead.
 */
const tableParagraphIds = (table: PMNode): string[] => {
  const ids: string[] = [];
  table.descendants((node) => {
    if (node.type.name === "table") return false;
    const id: unknown = node.attrs["paraId"];
    if (node.type.name === "paragraph" && typeof id === "string") ids.push(id);
    return node.type.name !== "paragraph";
  });
  return ids;
};

/** The blocks a batch's table insertions name, on `side` of them. */
const tableAnchors = (
  operations: readonly FolioDocumentOperation[],
  side: "after" | "before",
): ReadonlySet<string> =>
  new Set(
    operations.flatMap((operation) =>
      (operation.type === "insertTable" ||
        operation.type === "insertSignatureTable") &&
      (operation.position ?? "after") === side
        ? [operation.blockId]
        : [],
    ),
  );

const NO_BESIDE_DELETIONS: BesideDeletions = {
  deleted: new Set(),
  insertedBeside: new Set(),
  tables: {
    after: new Set(),
    before: new Set(),
    deleted: new Set(),
    deletedRows: new Map(),
  },
  paragraphsAfter: new Set(),
  landedEarlier: () => new Set(),
  blocksLandedEarlier: () => new Set(),
  wordsWrittenEarlier: () => new Set(),
  firstBetween: () => undefined,
  placedBeside: () => [],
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

/** Handles address isolated journal groups; no second document or PM history is retained. */
const STEP3_LISTED_OPS: ReadonlySet<FolioDocumentOperation["type"]> = new Set([
  "insertBeforeBlock",
  "insertAfterBlock",
  "deleteBlock",
  "replaceBlock",
  "mergeBlockWithNext",
  "splitBlock",
  "setBlockParagraphProperties",
  "insertTable",
  "insertSignatureTable",
  "formatRange",
]);

const cleanOffsetOfDocPos = (
  offsets: readonly number[],
  docPos: number,
): number => {
  let lo = 0;
  let hi = offsets.length - 1;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((offsets[mid] ?? 0) < docPos) lo = mid + 1;
    else hi = mid;
  }
  return lo;
};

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
    const skipped: FolioAIEditSkippedOperation[] = [];
    const normalizations: FolioAIEditNormalization[] = [];
    const refusals = new Map<string, CanonicalPublicOperationRefusal>();
    const resolved: (PreparedOperation & { plan: CanonicalBatchPlan })[] = [];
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
    let mintList = createBatchListMinter(() => readModel(session.document));
    const { diff } = wordDiffSessionFromOptions(options.wordDiff);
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
    const skip = (
      id: string,
      reason: FolioAIEditSkipReason,
      message?: string,
    ) => {
      skipped.push({
        id,
        reason,
        ...(message === undefined ? {} : { message }),
      });
    };
    // A refused resolution reports the ground it names, if any.
    const refuseResolution = (
      id: string,
      error: CanonicalPublicOperationResolutionError,
    ) => {
      if (error.ground !== undefined) refusals.set(id, error.ground);
      skip(id, error.reason, error.detail);
    };
    const result = (
      applied: FolioDocumentOperationResult["applied"],
      undoHandle: FolioDocumentOperationUndoHandle | null,
      disposition: "normal" | "refused" = "normal",
    ): FolioDocumentOperationResult => {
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
        nextRevisionId,
        ...(normalizations.length === 0 ? {} : { normalizations }),
      };
    };
    if (
      state &&
      projected.isOk() &&
      !session.isComposing &&
      batch.operations.length > 0 &&
      batch.operations.every(
        (operation) =>
          STEP3_LISTED_OPS.has(operation.type) &&
          blockMoveId(operation) === undefined,
      )
    ) {
      const snapshotProjection = projected.value;
      const snapshotDocument = readModel(session.document);
      const snapshotDoc = snapshotProjection.doc;
      const snapshotBookmarks = editingBookmarksOf(snapshotDoc);
      let snapshotNoteReferences: NoteReferenceLabels | undefined;
      const getSnapshotNoteReferences = () =>
        (snapshotNoteReferences ??= collectNoteReferenceLabels(snapshotDoc));
      const tracked = batch.mode !== "direct";
      const suggested = batch.mode === "suggested";
      const author = options.author ?? "AI";
      const date = options.revisionStamp?.date ?? new Date().toISOString();
      const allocate = createEditorIntentIdAllocator({
        reservedBlockIds: session.reservedBlockIds,
      });

      type BoundEntry = {
        operation: FolioDocumentOperation;
        snapshotBlockId: string;
        listStart?: ListStartPlace;
        logicalPoint?: TextPosition;
        logicalRange?: { from: TextPosition; to: TextPosition };
      };

      // Phase A: bind every operation once against the snapshot (contract 2).
      const boundEntries: (BoundEntry | null)[] = [];
      for (const operation of batch.operations) {
        if (
          suggested &&
          !CANONICAL_SUGGESTED_OPERATION_TYPES.has(operation.type)
        ) {
          skip(operation.id, "unsupportedMode");
          boundEntries.push(null);
          continue;
        }
        const referenceSet = references();
        const headings =
          options.undefinedReferences === "keep"
            ? referenceSet.definitions
            : headingStyles(referenceSet.definitions, operation);
        const undefinedReference = findUndefinedOperationReference({
          operation,
          numberingInstanceIds: referenceSet.numberingInstanceIds,
          styles:
            headings === undefined || headings === referenceSet.definitions
              ? referenceSet.styles
              : headingLookup(headings),
          undefinedReferences: options.undefinedReferences,
        });
        if (undefinedReference !== undefined) {
          skip(
            operation.id,
            undefinedReference.reason,
            undefinedReference.message,
          );
          boundEntries.push(null);
          continue;
        }
        const restated = this.restatedBesideEmptyControl({
          operation,
          options,
          state,
          story,
          diff,
          tracked,
          suggested,
          mintList,
          besideDeletions: NO_BESIDE_DELETIONS,
          batchComments: [],
          liveProjection: snapshotProjection,
        });
        if (restated.isErr()) {
          refuseResolution(operation.id, restated.error);
          boundEntries.push(null);
          continue;
        }
        const effective = restated.value.operation;
        const listStart = restated.value.listStart;
        const blockId =
          effective.type === "replaceRange" ||
          effective.type === "formatRange" ||
          effective.type === "commentOnRange"
            ? effective.range.blockId
            : effective.blockId;
        const anchor = Object.hasOwn(options.snapshot.anchors, blockId)
          ? options.snapshot.anchors[blockId]
          : undefined;
        if (anchor === undefined) {
          skip(operation.id, "missingBlock");
          boundEntries.push(null);
          continue;
        }
        const paragraph = snapshotProjection.paragraph(blockId);
        if (paragraph === undefined) {
          if (holdsParagraph(snapshotDoc, blockId)) {
            refusals.set(operation.id, INVALID_REQUEST);
            skip(
              operation.id,
              "unsupportedBlock",
              "The session has no address in this paragraph.",
            );
          } else {
            skip(operation.id, "missingBlock");
          }
          boundEntries.push(null);
          continue;
        }
        if (
          (effective.type === "insertTable" ||
            effective.type === "insertSignatureTable") &&
          !supportsTableInsertionMode(
            effective.type,
            options.batch.mode ?? "tracked-changes",
          )
        ) {
          skip(operation.id, "unsupportedMode");
          boundEntries.push(null);
          continue;
        }
        const hash = blockContentHash(paragraph.node, snapshotBookmarks);
        if (
          effective.precondition &&
          hash !== effective.precondition.blockContentHash
        ) {
          skip(operation.id, "preconditionFailed");
          boundEntries.push(null);
          continue;
        }
        if (hash !== anchor.contentHash) {
          skip(operation.id, "changedBlock");
          boundEntries.push(null);
          continue;
        }

        let logicalPoint: TextPosition | undefined;
        let logicalRange: { from: TextPosition; to: TextPosition } | undefined;
        if (effective.type === "splitBlock") {
          const clean = buildCleanBlockText(
            paragraph.node,
            paragraph.start - 1,
            {
              fieldResults: "text",
              noteReferences: getSnapshotNoteReferences(),
            },
          );
          const start = effective.offset;
          const end = start + (effective.separator?.length ?? 0);
          if (
            start <= 0 ||
            start >= clean.text.length ||
            clean.text.slice(start, end) !== (effective.separator ?? "")
          ) {
            skip(operation.id, "staleRange");
            boundEntries.push(null);
            continue;
          }
          const range = resolveCleanTextRange({
            cleanBlock: clean,
            startOffset: start,
            endOffset: end,
          });
          if (!range) {
            skip(operation.id, "unsupportedBlock");
            boundEntries.push(null);
            continue;
          }
          const from = snapshotProjection.addressAt(range.from);
          const to = snapshotProjection.addressAt(range.to);
          if (from.isErr() || to.isErr()) {
            refusals.set(operation.id, INVALID_REQUEST);
            skip(operation.id, "unsupportedBlock");
            boundEntries.push(null);
            continue;
          }
          if (end > start) logicalRange = { from: from.value, to: to.value };
          else logicalPoint = from.value;
        } else if (effective.type === "formatRange") {
          const clean = buildCleanBlockText(
            paragraph.node,
            paragraph.start - 1,
            {
              fieldResults: "text",
              noteReferences: getSnapshotNoteReferences(),
            },
          );
          const start = effective.range.startOffset;
          const end = effective.range.endOffset;
          if (
            hashFolioAIBlockText(clean.text.slice(start, end)) !==
            effective.range.selectedTextHash
          ) {
            skip(operation.id, "staleRange");
            boundEntries.push(null);
            continue;
          }
          const range = resolveCleanTextRange({
            cleanBlock: clean,
            startOffset: start,
            endOffset: end,
          });
          if (!range) {
            skip(operation.id, "unsupportedBlock");
            boundEntries.push(null);
            continue;
          }
          const from = snapshotProjection.addressAt(range.from);
          const to = snapshotProjection.addressAt(range.to);
          if (from.isErr() || to.isErr()) {
            refusals.set(operation.id, INVALID_REQUEST);
            skip(operation.id, "unsupportedBlock");
            boundEntries.push(null);
            continue;
          }
          logicalRange = { from: from.value, to: to.value };
        }

        boundEntries.push({
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          ...(logicalPoint === undefined ? {} : { logicalPoint }),
          ...(logicalRange === undefined ? {} : { logicalRange }),
        });
      }

      if (batch.atomic && skipped.length > 0) {
        for (const entry of boundEntries) {
          if (entry !== null) skip(entry.operation.id, "atomicBatchRejected");
        }
        return result([], null);
      }

      // Phase B: translate and apply each operation in listed order (contract 3 & 4).
      let document = snapshotDocument;
      let liveProjection = snapshotProjection;
      let liveNoteReferences: NoteReferenceLabels | undefined =
        snapshotNoteReferences;
      const getLiveNoteReferences = () =>
        (liveNoteReferences ??= collectNoteReferenceLabels(liveProjection.doc));
      const translator = BatchAddressTranslator.fromDocument(document, story);
      const liveReservedBlockIds = new Set(session.reservedBlockIds);
      const batches: (readonly DocumentOp[])[] = [];
      const operationStaging = session.beginVerifiedOperationStaging(
        canonicalOperationStagingAccess,
        lockAdmission,
      );
      let reuseStaging = true;
      const appliedById = new Map<
        string,
        FolioDocumentOperationResult["applied"][number]
      >();
      const deletionSpansById = new Map<
        string,
        readonly { from: number; to: number }[]
      >();
      const bodyOf = (read: Document) =>
        findStoryBody(read, story) ??
        panic("A committed public operation lost its story.");
      // Track paragraphs whose local context (self or immediate neighbour)
      // changed since `liveProjection` was last refreshed. Operations targeting
      // untouched regions reuse `liveProjection` without re-running `toProseDoc`.
      const dirtyBlockKeys = new Set<string>();
      let forceProjectionSync = false;
      const markNeighboursDirty = (blockId: string) => {
        const para = liveProjection.paragraph(blockId);
        if (para === undefined) {
          forceProjectionSync = true;
          return;
        }
        dirtyBlockKeys.add(idKey(blockId));
        const before = liveProjection.doc.resolve(para.start - 1).nodeBefore;
        if (
          before?.type.name === "paragraph" &&
          typeof before.attrs["paraId"] === "string"
        )
          dirtyBlockKeys.add(idKey(before.attrs["paraId"]));
        const after = liveProjection.doc.resolve(
          positionAfter(para, liveProjection.doc),
        ).nodeAfter;
        if (
          after?.type.name === "paragraph" &&
          typeof after.attrs["paraId"] === "string"
        )
          dirtyBlockKeys.add(idKey(after.attrs["paraId"]));
      };
      const syncLiveProjectionIfNeeded = (targetBlockId: string): boolean => {
        if (!forceProjectionSync && dirtyBlockKeys.size === 0) return true;
        const para = liveProjection.paragraph(targetBlockId);
        let needed =
          forceProjectionSync ||
          para === undefined ||
          dirtyBlockKeys.has(idKey(targetBlockId));
        if (!needed && para !== undefined) {
          const before = liveProjection.doc.resolve(para.start - 1).nodeBefore;
          if (
            before?.type.name === "paragraph" &&
            typeof before.attrs["paraId"] === "string" &&
            dirtyBlockKeys.has(idKey(before.attrs["paraId"]))
          )
            needed = true;
          const after = liveProjection.doc.resolve(
            positionAfter(para, liveProjection.doc),
          ).nodeAfter;
          if (
            after?.type.name === "paragraph" &&
            typeof after.attrs["paraId"] === "string" &&
            dirtyBlockKeys.has(idKey(after.attrs["paraId"]))
          )
            needed = true;
        }
        if (!needed) return true;
        const nextProjection = session.projectDraft(
          document,
          story,
          liveProjection,
        );
        if (nextProjection.isErr()) return false;
        liveProjection = nextProjection.value;
        dirtyBlockKeys.clear();
        forceProjectionSync = false;
        return true;
      };

      for (const entry of boundEntries) {
        if (entry === null) continue;
        const { operation, snapshotBlockId, listStart } = entry;
        let translatedOp: FolioDocumentOperation = operation;

        if (
          operation.type === "replaceBlock" ||
          operation.type === "deleteBlock" ||
          operation.type === "mergeBlockWithNext" ||
          operation.type === "setBlockParagraphProperties"
        ) {
          const moved = translator.translateBlock(snapshotBlockId);
          if (moved.status !== "ok") {
            skip(operation.id, moved.status);
            if (batch.atomic) break;
            continue;
          }
          translatedOp = { ...operation, blockId: moved.address.blockId };
        } else if (
          operation.type === "insertBeforeBlock" ||
          operation.type === "insertAfterBlock"
        ) {
          const moved = translator.translateGap(
            snapshotBlockId,
            operation.type === "insertAfterBlock" ? "after" : "before",
          );
          if (moved.status !== "ok") {
            skip(operation.id, moved.status);
            if (batch.atomic) break;
            continue;
          }
          translatedOp =
            moved.address.side === "after"
              ? {
                  ...operation,
                  type: "insertAfterBlock",
                  blockId: moved.address.blockId,
                  ...(moved.address.target === "table"
                    ? { tablePlacement: "besideTable" as const }
                    : {}),
                }
              : {
                  ...operation,
                  type: "insertBeforeBlock",
                  blockId: moved.address.blockId,
                  ...(moved.address.target === "table"
                    ? { tablePlacement: "besideTable" as const }
                    : {}),
                };
        } else if (
          operation.type === "insertTable" ||
          operation.type === "insertSignatureTable"
        ) {
          const moved = translator.translateGap(
            snapshotBlockId,
            operation.position === "before" ? "before" : "after",
          );
          if (moved.status !== "ok") {
            skip(operation.id, moved.status);
            if (batch.atomic) break;
            continue;
          }
          translatedOp = {
            ...operation,
            position: moved.address.side,
            blockId: moved.address.blockId,
          };
        } else if (operation.type === "splitBlock") {
          let moved:
            | ReturnType<typeof translator.translateRange>
            | ReturnType<typeof translator.translatePoint>;
          if (entry.logicalRange !== undefined) {
            moved = translator.translateRange(
              snapshotBlockId,
              entry.logicalRange.from.offset,
              entry.logicalRange.to.offset,
            );
          } else if (entry.logicalPoint !== undefined) {
            moved = translator.translatePoint(
              snapshotBlockId,
              entry.logicalPoint.offset,
              entry.logicalPoint.zeroWidthBefore,
            );
          } else {
            moved = panic("Bound splitBlock lost its logical offset");
          }
          if (moved.status !== "ok") {
            skip(operation.id, moved.status);
            if (batch.atomic) break;
            continue;
          }
          const liveBlockId = moved.address.blockId;
          if (!syncLiveProjectionIfNeeded(liveBlockId)) {
            skip(operation.id, "invalidResult", "Canonical projection failed.");
            return result([], null, "refused");
          }
          const liveLogicalOffset =
            "start" in moved.address
              ? moved.address.start
              : moved.address.offset;
          const livePara = liveProjection.paragraph(liveBlockId);
          if (livePara === undefined) {
            skip(operation.id, "missingBlock");
            if (batch.atomic) break;
            continue;
          }
          const gap = livePara.gaps.at(liveLogicalOffset)?.at(0);
          if (gap === undefined) {
            skip(operation.id, "staleRange");
            if (batch.atomic) break;
            continue;
          }
          const liveClean = buildCleanBlockText(
            livePara.node,
            livePara.start - 1,
            { fieldResults: "text", noteReferences: getLiveNoteReferences() },
          );
          const liveOffset = cleanOffsetOfDocPos(
            liveClean.offsets,
            livePara.start + gap.position,
          );
          translatedOp = {
            ...operation,
            blockId: liveBlockId,
            offset: liveOffset,
          };
        } else if (operation.type === "formatRange") {
          const logical =
            entry.logicalRange ??
            panic("Bound formatRange lost its logical range");
          const moved = translator.translateRange(
            snapshotBlockId,
            logical.from.offset,
            logical.to.offset,
          );
          if (moved.status !== "ok") {
            skip(operation.id, moved.status);
            if (batch.atomic) break;
            continue;
          }
          if (!syncLiveProjectionIfNeeded(moved.address.blockId)) {
            skip(operation.id, "invalidResult", "Canonical projection failed.");
            return result([], null, "refused");
          }
          const livePara = liveProjection.paragraph(moved.address.blockId);
          if (livePara === undefined) {
            skip(operation.id, "removedContent");
            if (batch.atomic) break;
            continue;
          }
          const startGap = livePara.gaps.at(moved.address.start)?.at(0);
          const endGap = livePara.gaps.at(moved.address.end)?.at(0);
          if (startGap === undefined || endGap === undefined) {
            skip(operation.id, "removedContent");
            if (batch.atomic) break;
            continue;
          }
          const liveClean = buildCleanBlockText(
            livePara.node,
            livePara.start - 1,
            { fieldResults: "text", noteReferences: getLiveNoteReferences() },
          );
          const liveStart = cleanOffsetOfDocPos(
            liveClean.offsets,
            livePara.start + startGap.position,
          );
          const liveEnd = cleanOffsetOfDocPos(
            liveClean.offsets,
            livePara.start + endGap.position,
          );
          translatedOp = {
            ...operation,
            range: {
              ...operation.range,
              blockId: moved.address.blockId,
              startOffset: liveStart,
              endOffset: liveEnd,
              selectedTextHash: hashFolioAIBlockText(
                liveClean.text.slice(liveStart, liveEnd),
              ),
            },
          };
        }

        const translatedBlockId =
          translatedOp.type === "replaceRange" ||
          translatedOp.type === "formatRange" ||
          translatedOp.type === "commentOnRange"
            ? translatedOp.range.blockId
            : translatedOp.blockId;
        if (!syncLiveProjectionIfNeeded(translatedBlockId)) {
          skip(operation.id, "invalidResult", "Canonical projection failed.");
          return result([], null, "refused");
        }
        const singleOptions: CanonicalPublicOperationOptions = {
          ...options,
          batch: { ...batch, operations: [translatedOp] },
        };
        const singleBeside: BesideDeletions =
          translatedOp.type === "deleteBlock"
            ? {
                ...NO_BESIDE_DELETIONS,
                deleted: new Set([translatedOp.blockId]),
              }
            : NO_BESIDE_DELETIONS;
        const compiled = this.resolveOperation({
          operation: translatedOp,
          ...(listStart === undefined ? {} : { listStart }),
          options: singleOptions,
          state,
          story,
          diff,
          tracked,
          suggested,
          mintList,
          besideDeletions: singleBeside,
          batchComments: [],
          liveProjection,
          liveDocument: document,
          liveNoteReferences: getLiveNoteReferences(),
          liveReservedBlockIds,
          skipSnapshotCheck: true,
        });
        if (compiled.isErr()) {
          refuseResolution(operation.id, compiled.error);
          if (batch.atomic) break;
          continue;
        }
        const resolvedOp: PreparedOperation = compiled.value;
        if (
          tracked &&
          batch.existingRevisions === "refuse-cross-author" &&
          createExistingRevisionGuard({
            doc: liveProjection.doc,
            author,
          })(
            canonicalBatchPlan({
              ...resolvedOp,
              projection: liveProjection,
              tracked,
              inputIndex: 0,
            }).claim,
          )
        ) {
          skip(
            operation.id,
            "existingRevisionConflict",
            EXISTING_REVISION_CONFLICT_MESSAGE,
          );
          if (batch.atomic) break;
          continue;
        }

        const authorIssue =
          (batch.mode === "direct"
            ? undefined
            : trackedChangeAuthorIssue(author)) ??
          (resolvedOp.type === "commented"
            ? commentAuthorIssue(author)
            : undefined);
        if (authorIssue !== undefined) {
          skip(operation.id, "invalidResult", authorIssue);
          if (batch.atomic) break;
          continue;
        }

        const suggestionId = suggestionIdOf(batch.mode, translatedOp);
        let intents = resolvedOp.intents;
        if (
          resolvedOp.keepsSectionBreak === true &&
          translatedOp.type === "deleteBlock"
        ) {
          intents = sectionEndDeletionAsItRuns({
            document,
            story,
            blockId: translatedOp.blockId,
            tracked,
          });
        }
        if (
          translatedOp.type === "deleteBlock" &&
          tracked &&
          translatedOp.moveId === undefined &&
          resolvedOp.keepsTablesApart !== true &&
          resolvedOp.followsPutTable !== true
        ) {
          intents = takenOverBreakRetractionAsItRuns({
            document,
            story,
            blockId: translatedOp.blockId,
            author,
            suggestionId,
            intents:
              resolvedOp.keepsSectionBreak === true
                ? intents
                : addedMarkBeforeTableAsItRuns({
                    document,
                    story,
                    blockId: translatedOp.blockId,
                    author,
                    intents,
                  }),
          });
        }
        let mergeAlreadySatisfied = false;
        if (translatedOp.type === "mergeBlockWithNext") {
          const joining = mergeIntentsAsItRuns({
            document,
            story,
            intents,
            mode: batch.mode,
          });
          if (!joining) {
            skip(
              operation.id,
              joining === null ? "missingBlock" : "unsupportedBlock",
              joining === null
                ? "The join paragraph is gone."
                : "No paragraph follows the join.",
            );
            if (batch.atomic) break;
            continue;
          }
          intents = joining.intents;
          mergeAlreadySatisfied =
            batch.mode === "tracked-changes" &&
            joining.separator === "omittedBeforeTable";
        }

        const headings =
          options.undefinedReferences === "keep"
            ? document.package.styles
            : headingStyles(document.package.styles, translatedOp);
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
          nextRevisionId,
          mode: batch.mode === "direct" ? "direct" : "tracked-changes",
          suggestionId,
          author,
          date,
          ...(withHeadings === document &&
          resolvedOp.type === "plain" &&
          reuseStaging
            ? { verifyOperation: operationStaging.apply }
            : {}),
        });
        if (compiledIntents.isErr()) {
          const failure = compilerRefusalSkip(compiledIntents.error);
          if (failure.refusal !== undefined)
            refusals.set(operation.id, failure.refusal);
          skip(operation.id, failure.reason, failure.message);
          if (batch.atomic) break;
          continue;
        }
        let nextDocument = compiledIntents.value.document;
        const operationBatches: (readonly DocumentOp[])[] = [
          ...compiledIntents.value.batches,
        ];
        let commentId: number | undefined;
        if (resolvedOp.type === "commented") {
          const { comment } = resolvedOp;
          const commentLease = batchLease;
          const id = freshCommentId(nextDocument, commentLease);
          const proposedBy =
            suggestionId === undefined
              ? {}
              : { proposedBySuggestionId: suggestionId };
          if (id.isErr()) {
            refusals.set(
              operation.id,
              groundForDocumentOpRefusal(id.error.reason),
            );
            skip(operation.id, "unsupportedBlock", id.error.message);
            if (batch.atomic) break;
            continue;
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
              refusals.set(operation.id, STALE);
              skip(
                operation.id,
                "missingBlock",
                "The comment anchor no longer exists.",
              );
              if (batch.atomic) break;
              continue;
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
            refusals.set(operation.id, commented.error.ground);
            skip(operation.id, "unsupportedBlock", commented.error.message);
            if (batch.atomic) break;
            continue;
          }
          nextDocument = commented.value.document;
          operationBatches.push(commented.value.ops);
          commentId = id.value;
        }

        if (
          operationBatches.every((ops) => ops.length === 0) &&
          !mergeAlreadySatisfied
        ) {
          skip(operation.id, "noopOperation");
          if (batch.atomic) break;
          continue;
        }
        const locked = lockViolationBetween({
          before: document,
          after: nextDocument,
          admission: lockAdmission,
        });
        if (locked !== null) {
          skip(
            operation.id,
            CONTENT_CONTROL_LOCK,
            `Refused: ${lockedControlMessage(locked)}`,
          );
          if (batch.atomic) break;
          continue;
        }

        const flatOps = operationBatches.flat();
        const blockIds = paragraphsPutIn({
          before: bodyOf(document),
          after: bodyOf(nextDocument),
        });
        for (const id of blockIds) liveReservedBlockIds.add(id);

        const deletedKey =
          translatedOp.type === "deleteBlock"
            ? idKey(translatedOp.blockId)
            : undefined;
        let paragraphIdentity: BatchAppliedIdentity | undefined =
          batch.mode === "direct"
            ? joinedParagraphsOf(translatedOp, intents)
            : trackedJoinOf(deletedKey, compiledIntents.value.absorbed);
        if (
          batch.mode === "direct" &&
          translatedOp.type === "deleteBlock" &&
          paragraphIdentity === undefined &&
          locateParagraphThroughTextBoxes(
            nextDocument,
            story,
            translatedOp.blockId,
          ) !== undefined
        ) {
          paragraphIdentity = {
            type: "retained",
            blockId: translatedOp.blockId,
          };
        }

        translator.record({
          ops: flatOps,
          before: document,
          ...(operation.type === "insertAfterBlock" ||
          ((operation.type === "insertTable" ||
            operation.type === "insertSignatureTable") &&
            operation.position !== "before")
            ? { insertedAfterSnapshotId: snapshotBlockId }
            : {}),
          ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
        });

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
          operation: translatedOp,
          intents,
          document: nextDocument,
          revisionIds,
        });
        normalizations.push(...resolvedOp.normalizations);
        if (resolvedOp.deletionSpans !== undefined)
          deletionSpansById.set(operation.id, resolvedOp.deletionSpans);
        document = nextDocument;
        batches.push(...stepBatches);
        if (reuseStaging)
          reuseStaging =
            compiledIntents.value.verifiedOperation !== undefined &&
            operationStaging.append(compiledIntents.value.verifiedOperation);
        nextRevisionId = Math.max(
          nextRevisionId,
          compiledIntents.value.nextRevisionId,
          (commentId ?? -1) + 1,
        );
        appliedById.set(operation.id, {
          id: operation.id,
          ...(commentId === undefined ? {} : { commentId }),
          ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
          ...(revisionId === undefined ? {} : { revisionId, revisionIds }),
          ...(suggestionId === undefined ? {} : { suggestionId }),
          ...(retiredCommentIds.length === 0 ? {} : { retiredCommentIds }),
          ...(blockIds.length === 0 ? {} : { blockIds }),
        });

        // Mark touched blocks and their immediate neighbours dirty so the next
        // operation only re-projects if it touches or borders a mutated block.
        if (
          stylesChanged ||
          translatedOp.type === "insertTable" ||
          translatedOp.type === "insertSignatureTable" ||
          commentId !== undefined
        ) {
          forceProjectionSync = true;
        } else {
          markNeighboursDirty(translatedBlockId);
          for (const id of blockIds) dirtyBlockKeys.add(idKey(id));
          if (paragraphIdentity?.type === "joined") {
            markNeighboursDirty(paragraphIdentity.blockId);
            markNeighboursDirty(paragraphIdentity.retiredBlockId);
          } else if (paragraphIdentity?.type === "deletedFinalHoldsPrevious") {
            markNeighboursDirty(paragraphIdentity.blockId);
            markNeighboursDirty(paragraphIdentity.retiredBlockId);
          }
        }
        if (
          flatOps.some(
            (op) =>
              op.type === DOCUMENT_OP_TYPES.ADD_NOTE ||
              op.type === DOCUMENT_OP_TYPES.REMOVE_NOTE,
          )
        )
          liveNoteReferences = undefined;
      }

      if (batch.atomic && skipped.length > 0) {
        const skippedIds = new Set(skipped.map(({ id }) => id));
        for (const { id } of batch.operations) {
          if (!skippedIds.has(id)) skip(id, "atomicBatchRejected");
        }
        return result([], null);
      }
      if (batches.every((ops) => ops.length === 0)) {
        return result(
          batch.operations.flatMap(({ id }) =>
            appliedById.has(id) ? [{ id }] : [],
          ),
          null,
        );
      }
      const prepared = projected.value
        .selectionAt(state)
        .andThen((selection) =>
          reuseStaging
            ? operationStaging.prepare(state, selection)
            : operationStaging.prepareBatches(state, batches, selection),
        );
      if (prepared.isErr()) {
        const { reason, ground, message } = prepared.error;
        const skipReason = stagingRefusalReason(reason, ground);
        for (const { id } of appliedById.values()) {
          if (reason !== "noChange") refusals.set(id, ground);
          skip(id, skipReason, message);
        }
        return result([], null);
      }
      if (batch.mode !== "direct" && batch.mode !== "suggested") {
        const trackedOperations = [...appliedById.values()];
        const review = createCanonicalBatchReview({
          story,
          admission: lockAdmission,
          before: { document: snapshotDocument, projection: state.doc },
          after: {
            document: prepared.value.document,
            projection: prepared.value.projection.doc,
          },
        });
        addRetiredCommentReceipts({
          before: state,
          after: prepared.value.projection.doc,
          applied: trackedOperations,
          operations: batch.operations,
          sourceRanges: deletionSpansById,
          acceptedCommentIds: review.acceptedCommentIds,
        });
        const message = canonicalTrackedBatchFidelityError({
          review,
          createdCommentIds: new Set(
            trackedOperations.flatMap(({ commentId }) =>
              commentId === undefined ? [] : [commentId],
            ),
          ),
          retiredCommentIds: trackedOperations.flatMap(
            ({ retiredCommentIds }) => retiredCommentIds ?? [],
          ),
        });
        if (message !== null) {
          for (const { id } of trackedOperations)
            skip(id, "invalidResult", message);
          return result([], null, "refused");
        }
      }
      keepStandingRevisionReceipts({
        document: prepared.value.document,
        applied: appliedById,
      });
      const applied = batch.operations.flatMap(({ id }) => {
        const entry = appliedById.get(id);
        if (entry === undefined) return [];
        return [
          batch.dryRun
            ? {
                id,
                ...(entry.paragraphIdentity === undefined
                  ? {}
                  : { paragraphIdentity: entry.paragraphIdentity }),
                ...(entry.retiredCommentIds === undefined
                  ? {}
                  : { retiredCommentIds: entry.retiredCommentIds }),
                ...(entry.blockIds === undefined
                  ? {}
                  : { blockIds: entry.blockIds }),
              }
            : entry,
        ];
      });
      if (batch.dryRun) return result(applied, null);
      const startVersion = session.version;
      if (!this.options.publish(prepared.value)) {
        for (const { id } of applied) skip(id, "documentNotEditable");
        return result([], null);
      }
      const handle = {
        type: "documentOperationUndo",
        id: `canonical-${this.handleNamespace}-${String(this.nextHandle++)}`,
      } as const;
      this.handles.push({
        handle,
        version: session.version,
        startVersion,
        story,
      });
      const excess = this.handles.length - this.options.undoLimit;
      if (excess > 0) this.handles.splice(0, excess);
      const committed =
        this.options.getState(story) ??
        panic("A story the batch just committed to has no state.");
      return {
        ...result(applied, handle),
        paragraphs: changedFolioParagraphs({
          read: options.snapshot,
          after: this.options.snapshotState(committed),
          story: publicStory,
        }),
      };
    }
    const batchComments = batch.operations.filter(
      (operation): operation is BatchCommentOperation =>
        operation.type === "commentOnBlock" ||
        operation.type === "commentOnRange",
    );
    let batchNoteReferences: NoteReferenceLabels | undefined;
    // Each block insertion and table insertion named as it lands
    // (`landingBeside`): beside the paragraph it then stands right beside, on
    // that side. A batch reads what its blocks stand beside by it.
    // Only a batch that deletes a paragraph reads a cell's paragraph by its
    // table: what lands beside a paragraph it deletes decides how it goes.
    let deletedIds: ReadonlySet<string> = new Set(
      batch.operations.flatMap((operation) =>
        operation.type === "deleteBlock" ? [operation.blockId] : [],
      ),
    );
    const landedBeside = (deleted: ReadonlySet<string>) => {
      const named = new Map<string, BlockInsertion | TableInsertion>();
      if (!state || projected.isErr()) return named;
      const projection = projected.value;
      // The gaps the paragraphs put so far land in, in input order.
      const gaps = new Set<number>();
      const landedGap = (landing: Landing): number | undefined => {
        const paragraph =
          landing === null ? undefined : projection.paragraph(landing.blockId);
        if (
          landing === null ||
          paragraph === undefined ||
          findOutermostTableBoundary(projection.doc, paragraph.start - 1) !==
            null
        )
          return undefined;
        return landing.side === "after"
          ? positionAfter(paragraph, projection.doc)
          : insertionGap(projection.doc, paragraph.start - 1, "before");
      };
      for (const operation of batch.operations)
        if (placesBlock(operation)) {
          const landing = landingBeside({
            operation,
            projection,
            noteReferences: (batchNoteReferences ??= collectNoteReferenceLabels(
              state.doc,
            )),
            deleted,
            // Read before this operation's own gap joins it.
            landedEarlier: gaps,
          });
          if (landing === undefined) continue;
          const gap = isBlockInsertion(operation)
            ? landedGap(landing)
            : undefined;
          if (gap !== undefined) gaps.add(gap);
          named.set(operation.id, namedBeside(operation, landing));
        }
      return named;
    };
    let landed = landedBeside(deletedIds);
    const placementsAsLanded = () =>
      batch.operations.map(
        (operation) => landed.get(operation.id) ?? operation,
      );
    let placements = placementsAsLanded();
    // A paragraph a cell's paragraph names, landing right beside one the
    // batch deletes that borders the table, is put beside that one, as the
    // deletion reads it.
    const addressed = (operation: FolioDocumentOperation) => {
      const landing = landed.get(operation.id);
      // A table put before a paragraph the batch deletes goes after the one
      // before it (`landingBeside`).
      if (
        landing !== undefined &&
        placesTable(landing) &&
        placesTable(operation) &&
        operation.position === "before" &&
        deletedIds.has(operation.blockId) &&
        landing.blockId !== operation.blockId
      )
        return landing;
      if (
        !isBlockInsertion(operation) ||
        landing === undefined ||
        landing.blockId === operation.blockId ||
        !deletedIds.has(landing.blockId) ||
        !projected.isOk()
      )
        return operation;
      const named = projected.value.paragraph(operation.blockId);
      const deleted = projected.value.paragraph(landing.blockId);
      const table =
        named === undefined
          ? null
          : findOutermostTableBoundary(projected.value.doc, named.start - 1);
      if (table === null || deleted === undefined) return operation;
      const borders =
        deleted.start - 1 ===
        (placementSide(landing) === "before"
          ? table.after
          : table.before - deleted.node.nodeSize);
      return borders ? landing : operation;
    };
    /**
     * The block boundary a paragraph the operation puts lands at, or with
     * `tables` a table too: put before a paragraph, at the start of its gap
     * (`insertionGap`).
     */
    // Each read once per operation: a batch of thousands of insertions asks
    // every one of them where the ones before it landed.
    const namedById = new Map(
      batch.operations.map((operation) => [operation.id, operation] as const),
    );
    const landingOfCache = new Map<string, number[]>();
    const landingOf = (
      operation: FolioDocumentOperation,
      tables = false,
    ): number[] => {
      const key = `${tables ? "t" : "p"}${operation.id}`;
      const cached = landingOfCache.get(key);
      if (cached !== undefined) return cached;
      const gaps = landingGapOf(operation, tables);
      landingOfCache.set(key, gaps);
      return gaps;
    };
    const landingGapOf = (
      operation: FolioDocumentOperation,
      tables: boolean,
    ): number[] => {
      const place =
        (isBlockInsertion(operation) || (tables && placesBlock(operation))) &&
        projected.isOk()
          ? projected.value.paragraph(operation.blockId)
          : undefined;
      if (place === undefined || !projected.isOk()) return [];
      // One a cell's paragraph names that goes beside its table lands there,
      // not in a gap a later insertion beside a paragraph reads.
      const named = namedById.get(operation.id);
      const source =
        named !== undefined && placesBlock(named)
          ? projected.value.paragraph(named.blockId)
          : undefined;
      if (
        named !== undefined &&
        source !== undefined &&
        !staysInAnchorCell({
          operation: named,
          doc: projected.value.doc,
          anchor: source,
        }) &&
        findOutermostTableBoundary(projected.value.doc, source.start - 1) !==
          null
      )
        return [];
      return [
        placesBlock(operation) && placementSide(operation) === "after"
          ? positionAfter(place, projected.value.doc)
          : insertionGap(projected.value.doc, place.start - 1, "before"),
      ];
    };
    /** The operations before `operationId`, in input order, that land. */
    /**
     * The gaps the landing operations before one land in: read from where
     * each gap is first landed in, kept once for the batch, not rebuilt from
     * every operation before each one.
     */
    const landedBefore = (
      standing: readonly FolioDocumentOperation[],
      tables: boolean,
    ) => {
      let first: Map<number, number> | undefined;
      return (operationId: string): ReadonlySet<number> => {
        if (first === undefined) {
          first = new Map();
          for (const operation of standing)
            for (const gap of landingOf(operation, tables))
              if (!first.has(gap))
                first.set(gap, placementIndex.get(operation.id) ?? 0);
        }
        const limit = placementIndex.get(operationId) ?? 0;
        return new Set(
          [...first].flatMap(([gap, at]) => (at < limit ? [gap] : [])),
        );
      };
    };
    const wordsWrittenBefore = (
      standing: readonly FolioDocumentOperation[],
    ) => {
      let first: Map<number, number> | undefined;
      return (operationId: string): ReadonlySet<number> => {
        if (projected.isErr()) return new Set();
        if (first === undefined) {
          first = new Map();
          for (const operation of standing) {
            if (!writesWords(operation)) continue;
            const paragraph = projected.value.paragraph(operation.blockId);
            if (paragraph === undefined) continue;
            const at = paragraph.start - 1;
            if (!first.has(at))
              first.set(at, placementIndex.get(operation.id) ?? 0);
          }
        }
        const limit = placementIndex.get(operationId) ?? 0;
        return new Set(
          [...first].flatMap(([at, index]) => (index < limit ? [at] : [])),
        );
      };
    };
    // A block its own paragraph refuses (gone, changed since the snapshot,
    // or not as its precondition read it) lands nowhere: the batch's
    // deletions read only the blocks that land beside them.
    const landsAsRequested = (operation: FolioDocumentOperation): boolean => {
      if (!placesBlock(operation) || !state || projected.isErr()) return true;
      const anchor = Object.hasOwn(options.snapshot.anchors, operation.blockId)
        ? options.snapshot.anchors[operation.blockId]
        : undefined;
      const paragraph = projected.value.paragraph(operation.blockId);
      if (anchor === undefined || paragraph === undefined) return false;
      const hash = blockContentHash(
        paragraph.node,
        editingBookmarksOf(projected.value.doc),
      );
      return (
        hash === anchor.contentHash &&
        (operation.precondition === undefined ||
          hash === operation.precondition.blockContentHash)
      );
    };
    // The landing ones, each named where it lands (`placements`).
    let landing = placements.filter((_placed, index) => {
      const named = batch.operations[index];
      return named !== undefined && landsAsRequested(named);
    });
    const placementIndex = new Map(
      placements.map(({ id }, index) => [id, index] as const),
    );
    const besideDeletionsOf = (
      standing: readonly FolioDocumentOperation[],
    ): BesideDeletions => {
      // Indexed once a pass: every deletion of a long run asks beside it.
      const placedBy = new Map<string, (BlockInsertion | TableInsertion)[]>();
      for (const operation of standing) {
        if (!placesBlock(operation)) continue;
        const placed = placedBy.get(operation.blockId);
        if (placed === undefined) placedBy.set(operation.blockId, [operation]);
        else placed.push(operation);
      }
      const deletedRows = new Map<PMNode, Set<number>>();
      const addedRows = new Set<PMNode>();
      if (projected.isOk())
        for (const operation of standing) {
          if (
            operation.type !== "deleteTableRow" &&
            operation.type !== "insertTableRow"
          )
            continue;
          const anchor = projected.value.paragraph(operation.blockId);
          if (anchor === undefined) continue;
          const row = findEnclosingTableRow(
            projected.value.doc,
            anchor.start - 1,
          );
          if (row === null) continue;
          if (operation.type === "insertTableRow") addedRows.add(row.table);
          else {
            const indices = deletedRows.get(row.table) ?? new Set<number>();
            indices.add(row.rowIndex);
            deletedRows.set(row.table, indices);
          }
        }
      // A row the current admission pass inserts can keep the table. The
      // pass removes refused operations from `standing` before replanning.
      for (const table of addedRows) deletedRows.delete(table);
      const tablesAfter = tableAnchors(standing, "after");
      const paragraphsAfter = new Set(
        standing.flatMap((operation) =>
          operation.type === "insertAfterBlock" ? [operation.blockId] : [],
        ),
      );
      const firstOn = (blockId: unknown, side: "before" | "after") =>
        typeof blockId === "string"
          ? placedBy
              .get(blockId)
              ?.find((placed) => placementSide(placed) === side)
          : undefined;
      return {
        deleted: deletedIds,
        firstBetween: (before, after) => {
          const left = firstOn(before, "after");
          const right = firstOn(after, "before");
          if (left === undefined || right === undefined) return left ?? right;
          const leftIndex = placementIndex.get(left.id);
          const rightIndex = placementIndex.get(right.id);
          if (leftIndex === undefined || rightIndex === undefined)
            panic("A gap insertion lost its input position.");
          return leftIndex < rightIndex ? left : right;
        },
        insertedBeside: new Set(
          standing.flatMap((operation) =>
            isBlockInsertion(operation) ? [operation.blockId] : [],
          ),
        ),
        tables: {
          after: tablesAfter,
          before: tableAnchors(standing, "before"),
          deleted: new Set(
            standing.flatMap((operation) =>
              operation.type === "deleteTable" ? [operation.blockId] : [],
            ),
          ),
          deletedRows,
        },
        paragraphsAfter,
        landedEarlier: landedBefore(standing, false),
        blocksLandedEarlier: landedBefore(standing, true),
        wordsWrittenEarlier: wordsWrittenBefore(standing),
        placedBeside: (blockId) => placedBy.get(blockId) ?? [],
      };
    };
    let besideDeletions = besideDeletionsOf(landing);
    const inputIndices = new Map(
      batch.operations.map(({ id }, index) => [id, index]),
    );
    const planned = (item: PreparedOperation) => {
      if (projected.isErr())
        return panic("A resolved batch lost its read projection");
      const inputIndex =
        inputIndices.get(item.operation.id) ??
        panic("A resolved operation lost its input position");
      return {
        ...item,
        plan: canonicalBatchPlan({
          ...item,
          projection: projected.value,
          tracked: batch.mode !== "direct",
          inputIndex,
        }),
      };
    };
    let claims = new BatchClaims();
    const conflictsWithRevision =
      batch.mode !== "direct" &&
      batch.existingRevisions === "refuse-cross-author" &&
      projected.isOk()
        ? createExistingRevisionGuard({
            doc: projected.value.doc,
            author: options.author ?? "AI",
          })
        : undefined;
    const refusesExistingRevision = ({
      operation,
      plan,
    }: ReturnType<typeof planned>) => {
      if (
        operation.type === "commentOnBlock" ||
        operation.type === "commentOnRange" ||
        !conflictsWithRevision?.(plan.claim)
      ) {
        return false;
      }
      skip(
        operation.id,
        "existingRevisionConflict",
        EXISTING_REVISION_CONFLICT_MESSAGE,
      );
      return true;
    };
    /** Skip a candidate an earlier operation of the batch already claims. */
    const skipsOverlap = (candidate: ReturnType<typeof planned>): boolean => {
      const claimedBy = claims.conflictOf(candidate.plan.claim);
      if (claimedBy === null) return false;
      skip(
        candidate.operation.id,
        "removedContent",
        `operation ${JSON.stringify(claimedBy)}, earlier in this batch, already claims its target.`,
      );
      return true;
    };
    const removedLines = new Set<string>();
    /** Skip a row or column deletion an earlier one of the batch already makes. */
    const skipsRepeatedRemoval = (
      candidate: ReturnType<typeof planned>,
    ): boolean => {
      const { removes } = candidate.plan;
      if (removes === null || !removedLines.has(tableLineRemovalKey(removes)))
        return false;
      skip(candidate.operation.id, "noopOperation");
      return true;
    };
    const admit = (candidate: ReturnType<typeof planned>) => {
      claims.add(candidate.operation.id, candidate.plan.claim);
      const { removes } = candidate.plan;
      if (removes !== null) removedLines.add(tableLineRemovalKey(removes));
      resolved.push(candidate);
    };
    /** Refused, but claiming the target their direct form would. */
    const claimedUnapplied: ReturnType<typeof planned>[] = [];
    // An operation the batch refuses takes no part, whatever the reason: a
    // refused placement lands nowhere and a refused deletion leaves its
    // paragraph standing for the others. When one the batch counted on is
    // refused, the batch resolves again without it, keeping its refusal;
    // the landing and deleted sets only shrink, so this ends.
    const admissionStart = skipped.length;
    const refusalsBefore = new Map(refusals);
    const withdrawn = new Map<
      string,
      {
        skip: FolioAIEditSkippedOperation;
        refusal: CanonicalPublicOperationRefusal | undefined;
        /** Refused only tracked, it still claims its direct target. */
        claimed: ReturnType<typeof planned> | undefined;
      }
    >();
    for (;;) {
      for (const operation of batch.operations) {
        const withdrawnSkip = withdrawn.get(operation.id);
        if (withdrawnSkip !== undefined) {
          skipped.push(withdrawnSkip.skip);
          if (withdrawnSkip.refusal !== undefined)
            refusals.set(operation.id, withdrawnSkip.refusal);
          if (withdrawnSkip.claimed !== undefined) {
            claims.add(operation.id, withdrawnSkip.claimed.plan.claim);
            claimedUnapplied.push(withdrawnSkip.claimed);
          }
          continue;
        }
        if (!state || projected.isErr() || session.isComposing) {
          skip(operation.id, "documentNotEditable");
          continue;
        }
        if (
          batch.mode === "suggested" &&
          !CANONICAL_SUGGESTED_OPERATION_TYPES.has(operation.type)
        ) {
          skip(operation.id, "unsupportedMode");
          continue;
        }
        // The same reference check the legacy engine runs, in the same
        // place: before the operation compiles.
        const referenceSet = references();
        // Kept references stand as they are spelled: a heading the document
        // does not define stays undefined rather than gaining a definition.
        const headings =
          options.undefinedReferences === "keep"
            ? referenceSet.definitions
            : headingStyles(referenceSet.definitions, operation);
        const undefinedReference = findUndefinedOperationReference({
          operation,
          numberingInstanceIds: referenceSet.numberingInstanceIds,
          styles:
            headings === undefined || headings === referenceSet.definitions
              ? referenceSet.styles
              : headingLookup(headings),
          undefinedReferences: options.undefinedReferences,
        });
        if (undefinedReference !== undefined) {
          skip(
            operation.id,
            undefinedReference.reason,
            undefinedReference.message,
          );
          continue;
        }
        const placement = addressed(operation);
        const target = {
          operation: placement,
          ...(placement !== operation && isBlockInsertion(operation)
            ? { requestedInsertion: operation }
            : {}),
        };
        const compiled = this.resolve({
          ...target,
          options,
          state,
          story,
          diff,
          tracked: batch.mode !== "direct",
          suggested: batch.mode === "suggested",
          mintList,
          besideDeletions,
          batchComments,
        });
        if (compiled.isErr()) {
          // An operation only the tracked vocabulary refuses still claims what
          // it would edit directly, so whether a later operation of the batch
          // overlaps it does not depend on the mode.
          const direct =
            compiled.error.refusedIn === "trackedMode"
              ? this.resolve({
                  ...target,
                  options,
                  state,
                  story,
                  diff,
                  tracked: false,
                  suggested: false,
                  mintList,
                  besideDeletions,
                  batchComments,
                })
              : undefined;
          if (direct?.isOk()) {
            const candidate = planned(direct.value);
            if (skipsRepeatedRemoval(candidate)) continue;
            if (refusesExistingRevision(candidate)) continue;
            if (skipsOverlap(candidate)) continue;
            claims.add(operation.id, candidate.plan.claim);
            claimedUnapplied.push(candidate);
          }
          refuseResolution(operation.id, compiled.error);
          continue;
        }
        const candidate = planned(compiled.value);
        if (skipsRepeatedRemoval(candidate)) continue;
        if (refusesExistingRevision(candidate)) continue;
        if (skipsOverlap(candidate)) continue;
        admit(candidate);
      }
      // An operation resolved beside a deleted paragraph that ends its run
      // counts on its other half; where that half did not resolve, it resolves
      // again on its own, against the operations that did.
      for (const item of [...resolved]) {
        if (item.besideDeletion !== true || !state) continue;
        // As requested: resolved beside the deletion, an insertion before the
        // paragraph may have been placed after it instead.
        const request =
          batch.operations.find(({ id }) => id === item.operation.id) ??
          panic("A resolved operation lost its request.");
        const operation = addressed(request);
        if (
          operation.type !== "deleteBlock" &&
          operation.type !== "insertAfterBlock" &&
          operation.type !== "insertBeforeBlock" &&
          operation.type !== "insertTable" &&
          operation.type !== "insertSignatureTable"
        )
          continue;
        const placedBeside = besideDeletions.placedBeside(operation.blockId);
        const partnered = resolved.some(({ operation: other }) =>
          operation.type === "deleteBlock"
            ? (isBlockInsertion(other) &&
                other.blockId === operation.blockId) ||
              // An insertion may be named by a cell's paragraph. A table
              // partners with the deletion only when it becomes the follower.
              placedBeside.some(
                (placed) =>
                  placed.id === other.id &&
                  (!placesTable(placed) || placementSide(placed) === "after"),
              )
            : // One moved past the deletion names the paragraph it deletes.
              other.type === "deleteBlock" &&
              "blockId" in item.operation &&
              other.blockId === item.operation.blockId,
        );
        if (partnered) continue;
        resolved.splice(resolved.indexOf(item), 1);
        // Conditional resolution may retire an accepted claim; rebuild only at
        // this boundary, so its old target cannot reject the independent retry.
        claims = new BatchClaims();
        for (const earlier of [...resolved, ...claimedUnapplied])
          claims.add(earlier.operation.id, earlier.plan.claim);
        const alone = this.resolve({
          operation: isBlockInsertion(request) ? request : operation,
          options,
          state,
          story,
          diff,
          tracked: batch.mode !== "direct",
          suggested: batch.mode === "suggested",
          mintList,
          besideDeletions: NO_BESIDE_DELETIONS,
          batchComments,
        });
        if (alone.isErr()) {
          refuseResolution(operation.id, alone.error);
          continue;
        }
        const candidate = planned(alone.value);
        if (refusesExistingRevision(candidate)) continue;
        if (skipsOverlap(candidate)) continue;
        admit(candidate);
      }
      const refused = new Map(
        skipped.slice(admissionStart).map((item) => [item.id, item] as const),
      );
      const standing = landing.filter(({ id }) => !refused.has(id));
      // A paragraph stays deleted while any deletion of it stands.
      const deletedNow = deletedIds;
      const keptParagraphs = new Set(
        batch.operations.flatMap((operation) =>
          operation.type === "deleteBlock" &&
          refused.has(operation.id) &&
          deletedNow.has(operation.blockId) &&
          !batch.operations.some(
            (other) =>
              other.type === "deleteBlock" &&
              other.blockId === operation.blockId &&
              !refused.has(other.id),
          )
            ? [operation.blockId]
            : [],
        ),
      );
      if (standing.length === landing.length && keptParagraphs.size === 0)
        break;
      for (const operation of batch.operations) {
        const item = refused.get(operation.id);
        if (
          item !== undefined &&
          (landing.some(({ id }) => id === operation.id) ||
            (operation.type === "deleteBlock" &&
              keptParagraphs.has(operation.blockId)))
        )
          withdrawn.set(operation.id, {
            skip: item,
            refusal: refusals.get(operation.id),
            claimed: claimedUnapplied.find(
              (candidate) => candidate.operation.id === operation.id,
            ),
          });
      }
      if (keptParagraphs.size > 0) {
        deletedIds = new Set(
          [...deletedIds].filter((id) => !keptParagraphs.has(id)),
        );
        landed = landedBeside(deletedIds);
        placements = placementsAsLanded();
        landingOfCache.clear();
      }
      landing = placements.filter((placed, index) => {
        const named = batch.operations[index];
        return (
          named !== undefined &&
          !withdrawn.has(placed.id) &&
          landsAsRequested(named)
        );
      });
      besideDeletions = besideDeletionsOf(landing);
      skipped.length = admissionStart;
      refusals.clear();
      for (const [id, refusal] of refusalsBefore) refusals.set(id, refusal);
      resolved.length = 0;
      claimedUnapplied.length = 0;
      removedLines.clear();
      claims = new BatchClaims();
      mintList = createBatchListMinter(() => readModel(session.document));
    }

    // A move id names one relocation, a move only when it reaches exactly one
    // source and one destination, as the legacy engine pairs them; an
    // unpaired id records a plain insertion or deletion and is reported.
    const moveSides = new Map<string, { from: number; to: number }>();
    for (const { operation } of resolved) {
      const moveId = blockMoveId(operation);
      if (moveId === undefined) continue;
      const sides = moveSides.get(moveId) ?? { from: 0, to: 0 };
      if (operation.type === "deleteBlock") sides.from += 1;
      else sides.to += 1;
      moveSides.set(moveId, sides);
    }
    // A suggested destination before its own source would cut the move.
    const unpairable = new Set(
      batch.mode === "suggested"
        ? resolved.flatMap(({ operation }) =>
            operation.type === "insertBeforeBlock" &&
            operation.moveId !== undefined &&
            resolved.some(
              (candidate) =>
                candidate.operation.type === "deleteBlock" &&
                candidate.operation.moveId === operation.moveId &&
                candidate.operation.blockId === operation.blockId,
            )
              ? [operation.moveId]
              : [],
          )
        : [],
    );
    const paired = (moveId: string) =>
      !unpairable.has(moveId) &&
      moveSides.get(moveId)?.from === 1 &&
      moveSides.get(moveId)?.to === 1;
    const pairedMoves = new Set<string>();
    for (const [index, item] of resolved.entries()) {
      const moveId = blockMoveId(item.operation);
      if (moveId === undefined) continue;
      if (!paired(moveId)) {
        normalizations.push({
          id: item.operation.id,
          code: "unpairedMove",
          moveId,
        });
        continue;
      }
      pairedMoves.add(moveId);
      const intents: EditorIntent[] = [];
      for (const intent of item.intents)
        intents.push(
          intent.type === "insertParagraphs" ||
            intent.type === "deleteParagraphs"
            ? Object.assign({}, intent, { move: true as const })
            : intent,
        );
      resolved[index] = { ...item, intents };
    }
    // What an operation only the tracked vocabulary refuses would edit directly
    // counts here too, so whether another is refused does not depend on the
    // mode.
    const shaping = [...resolved, ...claimedUnapplied].toSorted(
      (left, right) =>
        (inputIndices.get(left.operation.id) ?? 0) -
        (inputIndices.get(right.operation.id) ?? 0),
    );
    const refuseShapes = (
      items: readonly ReturnType<typeof planned>[],
      message: string,
    ): void => {
      for (const item of items) {
        shaping.splice(shaping.indexOf(item), 1);
        const index = resolved.indexOf(item);
        if (index < 0) continue;
        resolved.splice(index, 1);
        skip(item.operation.id, "unsupportedBlock", message);
      }
    };
    refuseShapes(rowShiftedCellShapes(shaping), ROW_SHIFTED_CELL_SHAPE);
    refuseShapes(columnEditedCellShapes(shaping), COLUMN_EDITED_CELL_SHAPE);
    if (projected.isOk())
      refuseShapes(
        rowClosingCellShapes({ items: shaping, doc: projected.value.doc }),
        ROW_CLOSING_CELL_SHAPE,
      );
    refuseShapes(overlappingCellShapes(shaping), OVERLAPPING_CELL_SHAPE);
    if (batch.atomic && skipped.length > 0) {
      for (const { operation } of resolved)
        skip(operation.id, "atomicBatchRejected");
      return result([], null);
    }
    if (!state || projected.isErr() || session.isComposing)
      return result([], null);
    const {
      ordered: executionOrder,
      insertionAfterSplit,
      retirementBefore,
      collapsedRunStarts,
    } = orderCanonicalBatch({
      items: resolved,
      doc: projected.value.doc,
      readsIncomingJoin: ({ plan, operation }) =>
        joinRunsParagraphsInto({
          doc: projected.value.doc,
          paragraphPos: plan.block,
          noteReferences: (batchNoteReferences ??= collectNoteReferenceLabels(
            state.doc,
          )),
          wordsWritten: besideDeletions.wordsWrittenEarlier(operation.id),
        }),
      mode: batch.mode ?? "tracked-changes",
    });
    let document = readModel(session.document);
    // The batch's comments run before its edits, each adding a reference
    // unit; the document once they stand maps the edits' pre-batch positions.
    const beforeBatch = document;
    let annotated: Document | undefined;
    // Each operation applied in turn: the commit folds them as batches.
    const batches: (readonly DocumentOp[])[] = [];
    const operationStaging = session.beginVerifiedOperationStaging(
      canonicalOperationStagingAccess,
      lockAdmission,
    );
    let reuseStaging = true;
    const appliedById = new Map<
      string,
      FolioDocumentOperationResult["applied"][number]
    >();
    const allocate = createEditorIntentIdAllocator({
      reservedBlockIds: session.reservedBlockIds,
    });
    const date = options.revisionStamp?.date ?? new Date().toISOString();
    type AdmittedOperation = (typeof resolved)[number];
    const insertedColumnCounts = new Map<string, number>();
    const recordColumnInsertion = (
      member: AdmittedOperation,
      counts: Map<string, number>,
    ) => {
      const column = member.plan.address;
      if (column.type !== "column" || !column.insertion) return;
      const key = getTableColumnCoordinateKey(column);
      const added =
        member.operation.type === "insertTableColumn"
          ? (member.operation.columnCount ?? 1)
          : 1;
      counts.set(key, (counts.get(key) ?? 0) + added);
    };
    type PrepareOperationOptions = {
      document: Document;
      resolvedOperation: AdmittedOperation;
      columnInsertions: ReadonlyMap<string, number>;
      nextRevisionId: number;
      idLease?: IdLease;
      paragraphAllocationLease?: IdLease;
      allocations?: CompilePublicIntentsOptions["allocations"];
      reservedBlockIds?: ReadonlySet<string>;
      verifyOperation?: PublicOperationStaging["apply"];
      commentAllocation?: {
        id: number;
        content: ReturnType<typeof canonicalCommentBody>;
      };
      /** Where joined-away paragraphs now live; the committed batch's by default. */
      survivors?: Survivors;
    };
    type DeclinedOperationOptions = {
      reason: FolioAIEditSkipReason;
      message?: string | undefined;
      refusal?: CanonicalPublicOperationRefusal | undefined;
    };
    const declined = ({
      reason,
      message,
      refusal,
    }: DeclinedOperationOptions) => ({
      type: "declined" as const,
      reason,
      message,
      refusal,
    });
    /**
     * The paragraph each paragraph an earlier operation of the batch joined
     * away now lives in: an edit of its properties edits that one, as it
     * does one at a time after that operation.
     */
    type Survivors = {
      survivorOf: Map<string, string>;
      /** Those whose words open the paragraph they now live in. */
      openingSurvivorOf: Map<string, string>;
      deletionSurvivorOf: Map<string, string>;
      /**
       * Each paragraph a block insertion of the batch put in, to that
       * operation's input index and landing gap, as an insertion that
       * copies across a join would encounter it in input order.
       */
      insertedBy: Map<string, InsertedParagraphOrigin>;
    };
    const committedSurvivors: Survivors = {
      survivorOf: new Map(),
      openingSurvivorOf: new Map(),
      deletionSurvivorOf: new Map(),
      insertedBy: new Map(),
    };
    const copySurvivors = (survivors: Survivors): Survivors => ({
      survivorOf: new Map(survivors.survivorOf),
      openingSurvivorOf: new Map(survivors.openingSurvivorOf),
      deletionSurvivorOf: new Map(survivors.deletionSurvivorOf),
      insertedBy: new Map(survivors.insertedBy),
    });
    /** Record in `survivors` the paragraphs `operation`'s batches put in. */
    const recordInsertedParagraphs = (
      { insertedBy }: Survivors,
      operation: FolioDocumentOperation,
      operationBatches: readonly (readonly DocumentOp[])[],
    ) => {
      if (!isBlockInsertion(operation)) return;
      const inputIndex =
        inputIndices.get(operation.id) ??
        panic("A batch operation lost its input index.");
      const origin = {
        inputIndex,
        gap: landingOf(landed.get(operation.id) ?? operation).at(0),
      };
      for (const ops of operationBatches)
        for (const op of ops)
          if (op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS)
            for (const { paraId } of op.blocks)
              if (paraId !== undefined) insertedBy.set(idKey(paraId), origin);
    };
    /**
     * Record in `survivors` the paragraphs `operation` absorbed, read in
     * `before`, the document it ran on.
     */
    const recordAbsorptions = (
      survivors: Survivors,
      operation: FolioDocumentOperation,
      absorptions: readonly ParagraphAbsorption[],
      before: Document,
    ) => {
      const { openingSurvivorOf } = survivors;
      const survivorMaps =
        operation.type === "deleteBlock"
          ? [survivors.survivorOf, survivors.deletionSurvivorOf]
          : [survivors.survivorOf];
      for (const absorption of absorptions) {
        const { absorbed, survivor } = absorption;
        const opens = opensSurvivor({ document: before, story, absorption });
        for (const map of survivorMaps) {
          for (const [gone, kept] of map)
            if (kept === idKey(absorbed)) map.set(gone, idKey(survivor));
          map.set(idKey(absorbed), idKey(survivor));
        }
        for (const [gone, kept] of openingSurvivorOf) {
          if (kept !== idKey(absorbed)) continue;
          if (opens) openingSurvivorOf.set(gone, idKey(survivor));
          else openingSurvivorOf.delete(gone);
        }
        if (opens) openingSurvivorOf.set(idKey(absorbed), idKey(survivor));
      }
    };
    // Preparation owns no session state: even comments and lock refusals are
    // facts until the batch chooses this attempt.
    const prepareOperation = ({
      document: sourceDocument,
      resolvedOperation,
      columnInsertions,
      nextRevisionId: firstRevisionId,
      idLease = batchLease,
      paragraphAllocationLease,
      allocations,
      reservedBlockIds = session.reservedBlockIds,
      verifyOperation,
      commentAllocation: admittedComment,
      survivors = committedSurvivors,
    }: PrepareOperationOptions) => {
      const { survivorOf, openingSurvivorOf, deletionSurvivorOf } = survivors;
      const { operation } = resolvedOperation;
      // An author no save accepts is refused before it is recorded: on a
      // tracked change, or on the comment the operation makes.
      const authorIssue =
        (batch.mode === "direct"
          ? undefined
          : trackedChangeAuthorIssue(options.author ?? "AI")) ??
        (resolvedOperation.type === "commented"
          ? commentAuthorIssue(options.author ?? "AI")
          : undefined);
      if (authorIssue !== undefined)
        return declined({ reason: "invalidResult", message: authorIssue });
      const retirement = retirementBefore(resolvedOperation)?.operation;
      const inserting = formattingIntentsAsItRuns({
        document: sourceDocument,
        story,
        survivorOf,
        openingSurvivorOf,
        deletionSurvivorOf,
        intents: insertionIntentsAsItRuns({
          document: sourceDocument,
          story,
          survivorOf,
          insertedBy: survivors.insertedBy,
          inputIndex:
            inputIndices.get(operation.id) ??
            panic("A batch operation lost its input index."),
          resolvedOperation,
          retiredOnto:
            retirement?.type === "deleteBlock" && appliedById.has(retirement.id)
              ? retirement.blockId
              : undefined,
        }),
      });
      const splitFollower = insertionAfterSplit.get(resolvedOperation);
      const placedAfterSplit =
        splitFollower === undefined
          ? inserting
          : inserting.map((intent) =>
              intent.type === "insertParagraphs"
                ? Object.assign({}, intent, {
                    at: { type: "before" as const, blockId: splitFollower },
                  })
                : intent,
            );
      const shift = batchCommentReferenceShift({
        before: beforeBatch,
        commented:
          resolvedOperation.plan.address.type === "annotation"
            ? sourceDocument
            : (annotated ?? sourceDocument),
      });
      // Pre-batch positions first take the batch's comment references; the
      // as-it-runs bindings below read the document as it stands, past them.
      const shifted = placedAfterSplit.map((intent) =>
        mapIntentPositions(intent, shift),
      );
      const rebound =
        resolvedOperation.joinsParagraphBefore === true ||
        resolvedOperation.collapsesRunStart === true
          ? deletionIntentsAsItRuns(sourceDocument, story, shifted)
          : shifted;
      const retired =
        resolvedOperation.retiresBreakBefore === true
          ? retiredBreakAsItRuns(sourceDocument, story, rebound)
          : rebound;
      let deleting = retired;
      if (
        resolvedOperation.keepsSectionBreak === true &&
        operation.type === "deleteBlock"
      )
        deleting = sectionEndDeletionAsItRuns({
          document: sourceDocument,
          story,
          blockId: operation.blockId,
          tracked: batch.mode !== "direct",
        });
      else if (collapsedRunStarts.has(resolvedOperation))
        deleting = collapsedRunStartIntentsAsItRuns({
          document: sourceDocument,
          story,
          deletionSurvivorOf,
          intents: retired,
        });
      else if (resolvedOperation.mayEndContainer === true)
        deleting = finalDeletionIntentsAsItRuns(sourceDocument, story, retired);
      const suggestionId = suggestionIdOf(batch.mode, operation);
      const retracting =
        operation.type === "deleteBlock" &&
        batch.mode !== "direct" &&
        operation.moveId === undefined &&
        resolvedOperation.keepsTablesApart !== true &&
        resolvedOperation.followsPutTable !== true
          ? takenOverBreakRetractionAsItRuns({
              document: sourceDocument,
              story,
              blockId: operation.blockId,
              author: options.author ?? "AI",
              suggestionId,
              intents:
                resolvedOperation.keepsSectionBreak === true
                  ? deleting
                  : addedMarkBeforeTableAsItRuns({
                      document: sourceDocument,
                      story,
                      blockId: operation.blockId,
                      author: options.author ?? "AI",
                      intents: deleting,
                    }),
            })
          : deleting;
      const joining =
        operation.type === "mergeBlockWithNext"
          ? mergeIntentsAsItRuns({
              document: sourceDocument,
              story,
              intents: retracting,
              mode: batch.mode,
            })
          : { intents: retracting, separator: "unchanged" };
      if (!joining)
        return declined({
          reason: joining === null ? "missingBlock" : "unsupportedBlock",
          message:
            joining === null
              ? "The join paragraph is gone."
              : "No paragraph follows the join.",
        });
      const { intents } = joining;
      const livePropertyRefusal = batchPropertyRefusal({
        document: sourceDocument,
        story,
        operation,
      });
      if (livePropertyRefusal !== undefined)
        return declined({
          reason: livePropertyRefusal.reason,
          message: livePropertyRefusal.message,
          refusal: livePropertyRefusal.canonicalRefusal,
        });
      const column = resolvedOperation.plan.address;
      const columnIntents =
        column.type === "column" && operation.type === "deleteTableColumn"
          ? mapColumnDeletionIntents({
              intents,
              columnIndex: column.columnIndex,
              inserted:
                columnInsertions.get(getTableColumnCoordinateKey(column)) ?? 0,
              insertedAfter:
                columnInsertions.get(
                  getTableColumnCoordinateKey({
                    ...column,
                    columnIndex: column.columnIndex + 1,
                  }),
                ) ?? 0,
            })
          : intents;
      const mappedIntents = tableIntentsAsItRuns({
        document: sourceDocument,
        story,
        projection: projected.value,
        plan: resolvedOperation.plan,
        intents: columnIntents,
      });
      const headings =
        options.undefinedReferences === "keep"
          ? sourceDocument.package.styles
          : headingStyles(sourceDocument.package.styles, operation);
      const withHeadings =
        headings === undefined || headings === sourceDocument.package.styles
          ? sourceDocument
          : {
              ...sourceDocument,
              package: { ...sourceDocument.package, styles: headings },
            };
      const compiled = compilePublicIntents({
        document: withHeadings,
        story,
        intents: mappedIntents,
        allocate,
        reservedBlockIds,
        idLease: idLease,
        ...(paragraphAllocationLease === undefined
          ? {}
          : { paragraphAllocationLease }),
        nextRevisionId: firstRevisionId,
        mode: batch.mode === "direct" ? "direct" : "tracked-changes",
        suggestionId,
        author: options.author ?? "AI",
        date,
        ...(allocations === undefined ? {} : { allocations }),
        ...(withHeadings === sourceDocument &&
        resolvedOperation.type === "plain" &&
        verifyOperation !== undefined
          ? { verifyOperation }
          : {}),
      });
      if (compiled.isErr())
        return declined(compilerRefusalSkip(compiled.error));
      let nextDocument = compiled.value.document;
      // Each application below settles at its own end: each is its own batch.
      const operationBatches = [...compiled.value.batches];
      if (
        operation.type === "mergeBlockWithNext" &&
        conflictsWithRevision !== undefined
      ) {
        if (
          overwritesForeignMergeFormatting({
            before: sourceDocument,
            after: nextDocument,
            story,
            ops: operationBatches.flat(),
            author: options.author ?? "AI",
          })
        ) {
          return declined({
            reason: "existingRevisionConflict",
            message: EXISTING_REVISION_CONFLICT_MESSAGE,
          });
        }
      }
      let commentId: number | undefined;
      let commentAllocation: PrepareOperationOptions["commentAllocation"];
      // A lease the batch takes only for its revision ids leaves comments to
      // their own allocator.
      const commentLease = session.idLease === undefined ? undefined : idLease;
      switch (resolvedOperation.type) {
        case "plain":
          break;
        case "commented": {
          const { comment } = resolvedOperation;
          const id =
            admittedComment === undefined
              ? freshCommentId(nextDocument, commentLease)
              : Result.ok(admittedComment.id);
          // A suggested operation's comment is proposed with it: pending,
          // never saved, accepted and rejected with the suggestion.
          const proposedBy = suggestionId === undefined ? {} : { suggestionId };
          if (comment.inserted === true) {
            const { firstAdded, lastAdded } = insertedCommentRange({
              before: sourceDocument,
              after: nextDocument,
              story,
              ops: compiled.value.batches.flat(),
            });
            if (id.isErr())
              return declined({
                reason: "unsupportedBlock",
                message: id.error.message,
                refusal: groundForDocumentOpRefusal(id.error.reason),
              });
            const commentContent =
              admittedComment?.content ??
              canonicalCommentBody(nextDocument, comment.text, commentLease);
            // Where the insertion added no paragraph a range can name, the
            // comment marks the place it went in instead.
            const commented = compileCanonicalComments({
              document: nextDocument,
              idLease: idLease,
              command: {
                type: "create",
                comment: {
                  id: id.value,
                  author: options.author ?? "AI",
                  date,
                  done: false,
                  content: commentContent,
                  ...proposedBy,
                },
                anchor:
                  firstAdded?.paraId === undefined ||
                  lastAdded?.paraId === undefined
                    ? { kind: "point", at: comment.to }
                    : {
                        kind: "range",
                        from: {
                          story,
                          blockId: firstAdded.paraId,
                          offset: 0,
                        },
                        to: {
                          story,
                          blockId: lastAdded.paraId,
                          offset: paragraphLength(lastAdded),
                        },
                      },
              },
            });
            if (commented.isErr())
              return declined({
                reason: "unsupportedBlock",
                message: commented.error.message,
                refusal: commented.error.ground,
              });
            nextDocument = commented.value.document;
            operationBatches.push(commented.value.ops);
            commentId = id.value;
            commentAllocation = { id: id.value, content: commentContent };
            break;
          }
          // The anchor paragraph at any depth: in a table cell or a content
          // control as much as in the story's own block list.
          const anchorIn = (current: Document) =>
            findCommentAnchorParagraph({
              document: current,
              story,
              blockId: comment.from.blockId,
            });
          const before = anchorIn(sourceDocument);
          const after = anchorIn(nextDocument);
          if (id.isErr())
            return declined({
              reason: "unsupportedBlock",
              message: id.error.message,
              refusal: groundForDocumentOpRefusal(id.error.reason),
            });
          // An earlier change of the batch took the paragraph the comment
          // was read against.
          if (before === undefined || after === undefined)
            return declined({
              reason: "missingBlock",
              message: "The comment anchor no longer exists.",
              refusal: STALE,
            });
          // A tracked edit's comment covers what the edit changed, from its
          // first revision to its last, as the legacy engine anchors it.
          const changed =
            batch.mode === "direct"
              ? undefined
              : revisionSpan(after.content, new Set(compiled.value.revisions));
          const from =
            changed === undefined
              ? shift(comment.from)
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
                    shift(comment.to).offset +
                    paragraphLength(after) -
                    paragraphLength(before),
                }
              : {
                  story: comment.from.story,
                  blockId: comment.from.blockId,
                  offset: changed.to,
                };
          const commentContent =
            admittedComment?.content ??
            canonicalCommentBody(nextDocument, comment.text, commentLease);
          const commented = compileCanonicalComments({
            document: nextDocument,
            idLease: idLease,
            command: {
              type: "create",
              comment: {
                id: id.value,
                author: options.author ?? "AI",
                date,
                done: false,
                content: commentContent,
                ...proposedBy,
              },
              anchor:
                to.offset === from.offset
                  ? { kind: "point", at: from }
                  : { kind: "range", from, to },
            },
          });
          if (commented.isErr())
            return declined({
              reason: "unsupportedBlock",
              message: commented.error.message,
              refusal: commented.error.ground,
            });
          nextDocument = commented.value.document;
          operationBatches.push(commented.value.ops);
          commentId = id.value;
          commentAllocation = { id: id.value, content: commentContent };
          break;
        }
        default: {
          const unreachable: never = resolvedOperation;
          panic(`Unknown resolved operation ${unreachable}`);
        }
      }
      // A pending mark already joins these paragraphs and there are no
      // surviving words for the requested separator. The merge is satisfied
      // without emitting an edit, so it must not reject an atomic batch.
      const mergeAlreadySatisfied =
        batch.mode === "tracked-changes" &&
        joining.separator === "omittedBeforeTable";
      if (
        operationBatches.every((ops) => ops.length === 0) &&
        !mergeAlreadySatisfied
      ) {
        return declined({ reason: "noopOperation" });
      }
      // An operation a content-control lock refuses is skipped on its own,
      // as the document's rule; the rest of the batch still applies.
      const locked = lockViolationBetween({
        before: sourceDocument,
        after: nextDocument,
        admission: lockAdmission,
      });
      if (locked !== null) {
        return declined({
          reason: CONTENT_CONTROL_LOCK,
          message: `Refused: ${lockedControlMessage(locked)}`,
        });
      }
      return {
        type: "prepared" as const,
        retiredCommentIds:
          batch.mode === "direct"
            ? []
            : [
                ...new Set([
                  ...commentsRetiredBetween(sourceDocument, nextDocument),
                  ...(resolvedOperation.retireCommentIds ?? []),
                ]),
              ],
        // The intents as they ran, which name what this operation joined.
        intents: mappedIntents,
        document: nextDocument,
        batches:
          withHeadings === sourceDocument
            ? operationBatches
            : [
                [
                  packageResourcesOpOf({
                    before: sourceDocument,
                    after: withHeadings,
                  }),
                ],
                ...operationBatches,
              ],
        nextRevisionId: Math.max(
          compiled.value.nextRevisionId,
          (commentId ?? -1) + 1,
        ),
        // A fold into a pending property change shares that change's id.
        revisionIds: [...compiled.value.revisions, ...compiled.value.folded],
        absorbed: compiled.value.absorbed,
        commentId,
        suggestionId,
        allocations: compiled.value.allocations,
        commentAllocation,
        verifiedOperation: compiled.value.verifiedOperation,
      };
    };
    type OperationAttempt = ReturnType<typeof prepareOperation>;
    /** The operations that resolved but were declined as they ran. */
    const declinedAsRun = new Set<string>();
    const bodyOf = (read: Document) =>
      findStoryBody(read, story) ??
      panic("A committed public operation lost its story.");
    const commitOperation = (
      resolvedOperation: AdmittedOperation,
      prepared: OperationAttempt,
    ) => {
      const { operation, normalizations: adjustments } = resolvedOperation;
      if (prepared.type === "declined") {
        if (prepared.refusal !== undefined)
          refusals.set(operation.id, prepared.refusal);
        skip(operation.id, prepared.reason, prepared.message);
        declinedAsRun.add(operation.id);
        return;
      }
      // The paragraph a deletion addresses, followed through the joins
      // before it, read before its own joins are recorded.
      const deletedKey =
        operation.type === "deleteBlock"
          ? (committedSurvivors.survivorOf.get(idKey(operation.blockId)) ??
            idKey(operation.blockId))
          : undefined;
      recordAbsorptions(
        committedSurvivors,
        operation,
        prepared.absorbed,
        document,
      );
      recordInsertedParagraphs(committedSurvivors, operation, prepared.batches);
      const blockIds = paragraphsPutIn({
        before: bodyOf(document),
        after: bodyOf(prepared.document),
      });
      const { commentId, suggestionId, revisionIds, retiredCommentIds } =
        prepared;
      normalizations.push(...adjustments);
      recordColumnInsertion(resolvedOperation, insertedColumnCounts);
      document = prepared.document;
      batches.push(...prepared.batches);
      if (reuseStaging)
        reuseStaging =
          prepared.verifiedOperation !== undefined &&
          operationStaging.append(prepared.verifiedOperation);
      nextRevisionId = Math.max(nextRevisionId, prepared.nextRevisionId);
      const revisionId = primaryRevisionId({
        operation,
        intents: prepared.intents,
        document: prepared.document,
        revisionIds,
      });
      const joined =
        batch.mode === "direct"
          ? joinedParagraphsOf(operation, prepared.intents)
          : trackedJoinOf(deletedKey, prepared.absorbed);
      appliedById.set(operation.id, {
        id: operation.id,
        ...(commentId === undefined ? {} : { commentId }),
        ...(joined === undefined ? {} : { paragraphIdentity: joined }),
        ...(revisionId === undefined ? {} : { revisionId, revisionIds }),
        ...(suggestionId === undefined ? {} : { suggestionId }),
        ...(retiredCommentIds.length === 0 ? {} : { retiredCommentIds }),
        ...(blockIds.length === 0 ? {} : { blockIds }),
      });
    };
    const inputOrder = new Map(
      batch.operations.map(({ id }, index) => [id, index]),
    );
    // Tracked, a deletion removes outright only a paragraph its author's own
    // insertion added whole.
    const batchRemovedBlockIds = new Set(
      resolved.flatMap(({ operation, keepsTablesApart }) => {
        if (operation.type !== "deleteBlock") return [];
        if (batch.mode === "direct")
          // One that keeps tables apart stays, emptied, between them.
          return keepsTablesApart === true ? [] : [operation.blockId];
        const located = locateParagraphThroughTextBoxes(
          beforeBatch,
          story,
          operation.blockId,
        );
        return operation.moveId === undefined &&
          takenBackWhole({
            paragraph: located?.blocks[located.index],
            author: options.author ?? "AI",
            suggestionId: suggestionIdOf(batch.mode, operation),
          })
          ? [operation.blockId]
          : [];
      }),
    );
    const orderOf = ({ operation }: AdmittedOperation) => {
      const order = inputOrder.get(operation.id);
      if (order === undefined)
        panic("A resolved insertion lost its batch order.");
      return order;
    };
    /**
     * Where an insertion stands among those at its gap: in batch order, but a
     * block put before one the direct batch deletes, placed after it instead
     * (`besideDeletion`), still goes ahead of the blocks put after it.
     */
    const placementOrderOf = (member: AdmittedOperation) =>
      member.besideDeletion === true &&
      placesBlock(member.operation) &&
      placementSide(member.operation) === "after"
        ? orderOf(member) - batch.operations.length
        : orderOf(member);
    const gaps = new Map<number, AdmittedOperation[]>();
    /** Where a member put outside its own gap's start landed, to that gap. */
    const joinedLandings = new Map<number, number>();
    const sourceGapOf = new Map<AdmittedOperation, number>();
    for (const member of executionOrder) {
      if (!placesBlock(member.operation)) continue;
      const place = canonicalInsertionGap({
        operation: member.operation,
        intents: member.intents,
        projection: projected.value,
        landedEarlier: besideDeletions.blocksLandedEarlier(member.operation.id),
      });
      if (place === undefined)
        panic("A resolved block insertion lost its placement.");
      sourceGapOf.set(member, place.gap);
      const { joinsGap } = place;
      const joined = joinsGap === undefined ? undefined : gaps.get(joinsGap);
      const gap =
        joinsGap !== undefined &&
        joined !== undefined &&
        joined.every(
          ({ operation }) => placesBlock(operation) && placesTable(operation),
        )
          ? joinsGap
          : place.gap;
      if (gap !== place.landing) joinedLandings.set(place.landing, gap);
      const members = gaps.get(gap) ?? [];
      members.push(member);
      gaps.set(gap, members);
    }
    const indices = new Map(
      executionOrder.map((member, index) => [member, index] as const),
    );
    // A block whose gap starts where a member of another gap landed (the
    // walk back over blocks accepting removes stops at that member) lands
    // right after it, in that member's gap.
    for (const [landedAt, joinedGap] of joinedLandings) {
      const startingThere = gaps.get(landedAt);
      const joined = gaps.get(joinedGap);
      if (startingThere === undefined || joined === undefined) continue;
      gaps.delete(landedAt);
      gaps.set(
        joinedGap,
        [...joined, ...startingThere].toSorted(
          (left, right) => (indices.get(left) ?? 0) - (indices.get(right) ?? 0),
        ),
      );
    }
    const intervals: { first: number; last: number }[] = [];
    const groupOf = new Map<AdmittedOperation, readonly AdmittedOperation[]>();
    for (const members of gaps.values()) {
      if (members.length < 2) continue;
      const first = members.at(0),
        last = members.at(-1);
      const from = first === undefined ? undefined : indices.get(first);
      const to = last === undefined ? undefined : indices.get(last);
      if (from === undefined || to === undefined)
        panic("An insertion group lost its execution interval.");
      intervals.push({ first: from, last: to });
      for (const member of members) groupOf.set(member, members);
    }
    const merged: typeof intervals = [];
    for (const interval of intervals.toSorted(
      (left, right) => left.first - right.first,
    )) {
      const previous = merged.at(-1);
      if (previous !== undefined && interval.first <= previous.last)
        previous.last = Math.max(previous.last, interval.last);
      else merged.push({ ...interval });
    }
    const alreadyInReplayOrder = (window: readonly AdmittedOperation[]) => {
      const first = window.at(0);
      const initial = first?.intents.at(0);
      if (
        first === undefined ||
        initial?.type !== "insertParagraphs" ||
        (initial.at.type !== "before" && initial.at.type !== "after")
      )
        return false;
      const group = groupOf.get(first);
      if (group?.length !== window.length) return false;
      const { type: side, blockId } = initial.at;
      const { at: replayAt } = gapAnchorBeforeFollower({
        anchor: { type: "paragraph", at: initial.at },
        projection: projected.value,
        removed: (id) => batchRemovedBlockIds.has(id),
      });
      if (replayAt.type !== side || replayAt.blockId !== blockId) return false;
      let previousOrder: number | undefined;
      for (const member of window) {
        const { operation, intents } = member;
        const intent = intents.at(0);
        if (
          groupOf.get(member) !== group ||
          member.type !== "plain" ||
          !isBlockInsertion(operation) ||
          operation.moveId !== undefined ||
          intents.length !== 1 ||
          intent?.type !== "insertParagraphs" ||
          intent.move !== undefined ||
          intent.newList !== undefined ||
          intent.at.type !== side ||
          intent.at.blockId !== blockId
        )
          return false;
        const order = placementOrderOf(member);
        if (
          previousOrder !== undefined &&
          (side === "before" ? order <= previousOrder : order >= previousOrder)
        )
          return false;
        previousOrder = order;
      }
      // These insertions only add paragraph IDs. Later siblings cannot take
      // any of the IDs an earlier member already selected from the free space.
      return true;
    };
    /** The anchor a gap's insertions replay against, read from its first. */
    const replayAnchorOf = (first: AdmittedOperation) => {
      const place =
        canonicalInsertionGap({
          operation: first.operation,
          intents: first.intents,
          projection: projected.value,
        }) ?? panic("An admitted insertion lost its source placement.");
      // Beside a table, by the paragraph on that side, unless the batch
      // removes that one first. A paragraph is gone too when a deletion the
      // order ran first took it back whole, as its author's own insertion
      // added it by the time the deletion ran.
      const removed = (id: string) =>
        batchRemovedBlockIds.has(id) ||
        locateParagraphThroughTextBoxes(document, story, id) === undefined;
      const lowered = tableSideAsParagraph(place.anchor, projected.value);
      return gapAnchorBeforeFollower({
        anchor:
          lowered.type === "paragraph" && removed(lowered.at.blockId)
            ? place.anchor
            : lowered,
        projection: projected.value,
        removed,
      });
    };
    const windows = new Map<AdmittedOperation, readonly AdmittedOperation[]>();
    for (const interval of merged) {
      const first = executionOrder.at(interval.first);
      if (first === undefined)
        panic("An insertion window lost its first operation.");
      const window = executionOrder.slice(interval.first, interval.last + 1);
      if (
        batchLease === undefined &&
        batch.mode !== "suggested" &&
        alreadyInReplayOrder(window)
      )
        continue;
      windows.set(first, window);
    }
    const completed = new Set<string>();
    for (const resolvedOperation of executionOrder) {
      if (completed.has(resolvedOperation.operation.id)) continue;
      if (resolvedOperation.plan.address.type !== "annotation")
        annotated ??= document;
      const window = windows.get(resolvedOperation);
      // The ordinary one-operation path performs no admission replay or census.
      if (window === undefined) {
        commitOperation(
          resolvedOperation,
          prepareOperation({
            document,
            resolvedOperation,
            nextRevisionId,
            columnInsertions: insertedColumnCounts,
            ...(reuseStaging
              ? { verifyOperation: operationStaging.apply }
              : {}),
          }),
        );
        continue;
      }
      type AdmittedMember = {
        resolvedOperation: AdmittedOperation;
        firstRevisionId: number;
        ids: LeasedId[];
        ops: readonly DocumentOp[];
        allocations: NonNullable<CompilePublicIntentsOptions["allocations"]>;
        commentAllocation: PrepareOperationOptions["commentAllocation"];
      };
      const admitted: AdmittedMember[] = [];
      const declinedMembers: {
        resolvedOperation: AdmittedOperation;
        prepared: OperationAttempt;
      }[] = [];
      const admissionColumns = new Map(insertedColumnCounts);
      let admissionDocument = document;
      let admissionRevisionId = nextRevisionId;
      let admissionCensus:
        | { type: "paragraphs"; ids: Set<number> | undefined }
        | { type: "package" } =
        batchLease === undefined
          ? { type: "paragraphs", ids: undefined }
          : { type: "package" };
      const rejectParagraphWindow = () => {
        if (batchLease !== undefined) return "lease";
        if (batch.mode === "suggested") return "suggestion";
        if (!window.every(isPlainInsertion)) return "windowShape";
        return undefined;
      };
      const paragraphWindowRejection = rejectParagraphWindow();
      const cursor = startParagraphAdmissionCursor(paragraphWindowRejection);
      // A member admitted after one that joins a paragraph away (a direct
      // deletion of a join's last paragraph, say) is bound to the paragraph
      // that now holds it, as when the window commits.
      const admissionSurvivors = copySurvivors(committedSurvivors);
      for (const member of window) {
        completed.add(member.operation.id);
        const admissionOptions = {
          document: admissionDocument,
          columnInsertions: admissionColumns,
          resolvedOperation: member,
          nextRevisionId: admissionRevisionId,
          survivors: admissionSurvivors,
        };
        const nextLease = cursor.nextLease();
        let prepared = prepareOperation({
          ...admissionOptions,
          ...(nextLease.type === "bounded"
            ? { paragraphAllocationLease: nextLease.lease }
            : {}),
        });
        // An allocation or validator refusal is still determined by the
        // ordinary compiler, with its original exhaustion diagnostics.
        if (nextLease.type === "bounded" && prepared.type === "declined")
          prepared = prepareOperation(admissionOptions);
        // Refused the mark of a paragraph under review beside a block of its
        // gap admitted before it (a table now after the paragraph it names,
        // say), it is admitted where the gap replays, as it then runs.
        const group = groupOf.get(member);
        const lead =
          group === undefined
            ? undefined
            : admitted.find(
                (entry) => groupOf.get(entry.resolvedOperation) === group,
              )?.resolvedOperation;
        if (
          prepared.type === "declined" &&
          prepared.reason === "pendingParagraphMarkDeletion" &&
          lead !== undefined
        ) {
          const replayed = prepareOperation({
            ...admissionOptions,
            resolvedOperation: {
              ...member,
              intents: placeInsertionIntents({
                intents: member.intents,
                anchor: replayAnchorOf(lead),
                placement: "following",
              }),
            },
          });
          if (replayed.type !== "declined") prepared = replayed;
        }
        if (prepared.type === "declined") {
          declinedMembers.push({ resolvedOperation: member, prepared });
          continue;
        }
        recordColumnInsertion(member, admissionColumns);
        const paragraphs =
          admissionCensus.type === "paragraphs"
            ? plainInsertedParagraphIds(prepared.batches.flat())
            : undefined;
        cursor.commit(paragraphs);
        let ids: LeasedId[];
        if (admissionCensus.type === "paragraphs" && paragraphs !== undefined) {
          // Without a lease replay reserves only sibling paragraph IDs. Seed
          // the numeric set from the full census to preserve legacy spellings.
          admissionCensus.ids ??= new Set(
            leasedIdCensus(admissionDocument).paragraph,
          );
          ids = [];
          for (const id of paragraphs) {
            if (admissionCensus.ids.has(id)) continue;
            admissionCensus.ids.add(id);
            ids.push({ kind: ID_LEASE_KINDS.PARAGRAPH, id });
          }
        } else {
          ids = introducedDocumentIds({
            before: admissionDocument,
            after: prepared.document,
          });
          admissionCensus = { type: "package" };
        }
        admitted.push({
          resolvedOperation: member,
          firstRevisionId: admissionRevisionId,
          allocations: prepared.allocations,
          ops: prepared.batches.flat(),
          commentAllocation: prepared.commentAllocation,
          ids,
        });
        recordAbsorptions(
          admissionSurvivors,
          member.operation,
          prepared.absorbed,
          admissionDocument,
        );
        recordInsertedParagraphs(
          admissionSurvivors,
          member.operation,
          prepared.batches,
        );
        admissionDocument = prepared.document;
        admissionRevisionId = prepared.nextRevisionId;
      }
      const admissionOf = new Map(
        admitted.map((member) => [member.resolvedOperation, member] as const),
      );
      const ordered: {
        member: AdmittedMember;
        operation: AdmittedOperation;
      }[] = [];
      const scheduled = new Set<AdmittedOperation>();
      for (const member of admitted) {
        if (scheduled.has(member.resolvedOperation)) continue;
        const group = groupOf.get(member.resolvedOperation);
        const partners =
          group === undefined
            ? []
            : group.flatMap((sourceMember) => {
                const admission = admissionOf.get(sourceMember);
                return admission === undefined ? [] : [admission];
              });
        const first = partners.at(0);
        if (first === undefined || partners.length === 1) {
          scheduled.add(member.resolvedOperation);
          ordered.push({ member, operation: member.resolvedOperation });
          continue;
        }
        const anchor = replayAnchorOf(first.resolvedOperation);
        const placed = partners.toSorted((left, right) => {
          const leftGap =
            sourceGapOf.get(left.resolvedOperation) ??
            panic("An insertion group lost its source gap.");
          const rightGap =
            sourceGapOf.get(right.resolvedOperation) ??
            panic("An insertion group lost its source gap.");
          return (
            (leftGap - rightGap ||
              placementOrderOf(left.resolvedOperation) -
                placementOrderOf(right.resolvedOperation)) *
            (anchor.at.type === "before" ? 1 : -1)
          );
        });
        for (const [index, partner] of placed.entries()) {
          scheduled.add(partner.resolvedOperation);
          ordered.push({
            member: partner,
            operation: {
              ...partner.resolvedOperation,
              intents: placeInsertionIntents({
                intents: partner.resolvedOperation.intents,
                anchor,
                placement: index === 0 ? "first" : "following",
              }),
            },
          });
        }
      }
      const paragraphRejection =
        paragraphWindowRejection ??
        (ordered.every(({ operation }) => isPlainInsertion(operation))
          ? undefined
          : "windowShape");
      const paragraphReplay = planReplayParagraphIds(
        paragraphRejection,
        paragraphRejection === undefined
          ? ordered.map(({ member, operation }) => ({
              id: operation.operation.id,
              ops: member.ops,
              ids: member.ids,
            }))
          : [],
      );
      for (const declinedMember of declinedMembers)
        commitOperation(
          declinedMember.resolvedOperation,
          declinedMember.prepared,
        );
      for (const { member, operation: replayOperation } of ordered) {
        const idLease =
          batchLease === undefined
            ? undefined
            : insertionMemberIdLease({
                lease: batchLease,
                siblings: admitted
                  .filter((other) => other !== member)
                  .map(({ ids }) => ids),
              });
        let reservedBlockIds = session.reservedBlockIds;
        let paragraphAllocationLease: IdLease | undefined;
        if (paragraphReplay.type === "admitted") {
          paragraphAllocationLease = paragraphReplay.leases.get(
            replayOperation.operation.id,
          );
          if (paragraphAllocationLease === undefined)
            panic("An insertion lost its paragraph lease.");
        } else {
          const reserved = new Set(session.reservedBlockIds);
          for (const other of admitted) {
            if (other === member) continue;
            for (const { kind, id } of other.ids) {
              if (kind === "paragraph") reserved.add(formatParaId(id));
            }
          }
          const droppedCarrier = droppedInsertionCarrier({
            admitted: member.resolvedOperation.intents,
            replayed: replayOperation.intents,
            ops: member.ops,
          });
          if (droppedCarrier !== undefined) reserved.add(droppedCarrier);
          reservedBlockIds = reserved;
        }
        const replayOptions = {
          document,
          columnInsertions: insertedColumnCounts,
          resolvedOperation: replayOperation,
          nextRevisionId: member.firstRevisionId,
          reservedBlockIds,
          ...(paragraphAllocationLease === undefined
            ? {}
            : { paragraphAllocationLease }),
          ...(reuseStaging ? { verifyOperation: operationStaging.apply } : {}),
          ...(member.commentAllocation === undefined
            ? {}
            : { commentAllocation: member.commentAllocation }),
          ...(idLease === undefined ? {} : { idLease }),
        };
        let prepared = prepareOperation({
          ...replayOptions,
          allocations: member.allocations,
        });
        // Replayed where it lands beside the others of its gap, a member may
        // need other ids than it was admitted with: it allocates them afresh,
        // from its own lease when the session holds one, and takes revision
        // ids past every admitted member's.
        if (prepared.type === "declined")
          prepared = prepareOperation({
            ...replayOptions,
            nextRevisionId: Math.max(nextRevisionId, admissionRevisionId),
          });
        // A deletion the blocks landed before it leave nothing to do is
        // skipped, as it is one at a time.
        // A block whose properties differ from those a block landed before it
        // gave the deleted last paragraph is refused, as one at a time.
        if (
          prepared.type === "declined" &&
          ((prepared.reason === "noopOperation" &&
            replayOperation.operation.type === "deleteBlock") ||
            (prepared.reason === "pendingParagraphPropertyChange" &&
              isBlockInsertion(replayOperation.operation)))
        ) {
          commitOperation(replayOperation, prepared);
          continue;
        }
        if (prepared.type === "declined")
          panic(`Admitted insertion failed when ordered: ${prepared.message}`);
        commitOperation(replayOperation, prepared);
      }
      nextRevisionId = Math.max(nextRevisionId, admissionRevisionId);
    }
    // A move half that did not apply leaves the other a plain insertion or
    // deletion, reported unpaired: the batch applies again without the move.
    const applyingHalves = new Map<string, number>();
    for (const { operation } of resolved) {
      const moveId = blockMoveId(operation);
      if (moveId !== undefined && appliedById.has(operation.id))
        applyingHalves.set(moveId, (applyingHalves.get(moveId) ?? 0) + 1);
    }
    const orphaned = new Set(
      [...pairedMoves].filter((moveId) => applyingHalves.get(moveId) === 1),
    );
    if (orphaned.size > 0) {
      const orphanedMove = (operation: FolioDocumentOperation) => {
        const moveId = blockMoveId(operation);
        return moveId !== undefined && orphaned.has(moveId);
      };
      const plain = this.apply({
        ...options,
        batch: {
          ...batch,
          operations: batch.operations.map((operation) =>
            orphanedMove(operation) ? withoutMove(operation) : operation,
          ),
        },
      });
      const appliedIds = new Set(plain.applied.map(({ id }) => id));
      return {
        ...plain,
        normalizations: [
          ...(plain.normalizations ?? []),
          ...batch.operations.flatMap((operation) => {
            const moveId = blockMoveId(operation);
            return moveId !== undefined &&
              orphaned.has(moveId) &&
              appliedIds.has(operation.id)
              ? [{ id: operation.id, code: "unpairedMove" as const, moveId }]
              : [];
          }),
        ],
      };
    }
    // The batch's deletions and merges were resolved beside the blocks it
    // places or removes there. Replan beside the blocks that actually land
    // or stay, and preserve the original refusal for each excluded operation.
    const declinedLayoutChanges = new Set(
      batch.atomic
        ? []
        : batch.operations.flatMap((operation) =>
            (placesBlock(operation) && declinedAsRun.has(operation.id)) ||
            ((operation.type === "deleteTable" ||
              operation.type === "deleteTableRow" ||
              operation.type === "insertTableRow") &&
              !appliedById.has(operation.id) &&
              besideDeletions.deleted.size > 0)
              ? [operation.id]
              : [],
          ),
    );
    if (
      declinedLayoutChanges.size > 0 &&
      batch.operations.some(
        ({ type }) => type === "deleteBlock" || type === "mergeBlockWithNext",
      )
    ) {
      const rest = this.apply({
        ...options,
        batch: {
          ...batch,
          operations: batch.operations.filter(
            ({ id }) => !declinedLayoutChanges.has(id),
          ),
        },
      });
      const declinedSkips = skipped.flatMap((failure) => {
        if (!declinedLayoutChanges.has(failure.id)) return [];
        const canonicalRefusal = refusals.get(failure.id);
        return [canonicalRefusal ? { ...failure, canonicalRefusal } : failure];
      });
      const allSkipped = [...rest.skipped, ...declinedSkips].toSorted(
        (left, right) =>
          (inputOrder.get(left.id) ?? 0) - (inputOrder.get(right.id) ?? 0),
      );
      return {
        ...rest,
        skipped: allSkipped,
        issues: getFolioDocumentOperationIssues(batch.operations, allSkipped),
        receipts: getFolioDocumentOperationReceiptsForStory({
          operations: batch.operations,
          applied: rest.applied,
          story: publicStory,
        }),
      };
    }
    if (batch.atomic && skipped.length > 0) {
      for (const { id } of appliedById.values())
        skip(id, "atomicBatchRejected");
      return result([], null);
    }
    if (batches.every((ops) => ops.length === 0))
      return result(
        batch.operations.flatMap(({ id }) =>
          appliedById.has(id) ? [{ id }] : [],
        ),
        null,
      );
    const prepared = projected.value
      .selectionAt(state)
      .andThen((selection) =>
        reuseStaging
          ? operationStaging.prepare(state, selection)
          : operationStaging.prepareBatches(state, batches, selection),
      );
    if (prepared.isErr()) {
      // A batch that changes nothing is a no-op, not a refusal; any other
      // refusal reports the session's own ground.
      const { reason, ground, message } = prepared.error;
      const skipReason = stagingRefusalReason(reason, ground);
      for (const { id } of appliedById.values()) {
        if (reason !== "noChange") refusals.set(id, ground);
        skip(id, skipReason, message);
      }
      return result([], null);
    }
    addJoinedParagraphReceipts({
      absorptions: prepared.value.touched.absorbed,
      operations: batch.operations,
      applied: appliedById,
    });
    if (batch.mode === "direct") {
      const finalBody = findStoryBody(prepared.value.document, story);
      if (finalBody === undefined)
        panic("A committed public operation lost its story.");
      const finalIds = new Set(
        paragraphsThroughTextBoxes(prepared.value.document, story).map(
          ({ paragraph }) => paragraph.paraId,
        ),
      );
      for (const operation of batch.operations) {
        const entry = appliedById.get(operation.id);
        if (entry === undefined) continue;
        const identity = entry.paragraphIdentity;
        const retirement =
          identity === undefined ? undefined : paragraphRetirementOf(identity);
        if (retirement !== undefined) {
          // A later insertion can leave the retired paragraph standing apart.
          if (
            finalIds.has(retirement.retiredBlockId) &&
            finalIds.has(retirement.blockId)
          )
            entry.paragraphIdentity = {
              type: "retained",
              blockId: retirement.blockId,
            };
          continue;
        }
        if (operation.type === "deleteBlock" && finalIds.has(operation.blockId))
          entry.paragraphIdentity = {
            type: "retained",
            blockId: operation.blockId,
          };
      }
    } else if (batch.mode !== "suggested") {
      const trackedOperations = [...appliedById.values()];
      const originalDocument = readModel(session.document);
      const review = createCanonicalBatchReview({
        story,
        admission: lockAdmission,
        before: { document: originalDocument, projection: state.doc },
        after: {
          document: prepared.value.document,
          projection: prepared.value.projection.doc,
        },
      });
      addRetiredCommentReceipts({
        before: state,
        after: prepared.value.projection.doc,
        applied: trackedOperations,
        operations: batch.operations.filter(
          (operation) =>
            operation.type !== "deleteBlock" ||
            operation.moveId === undefined ||
            !pairedMoves.has(operation.moveId),
        ),
        sourceRanges: new Map(
          resolved.flatMap(({ operation, deletionSpans }) =>
            deletionSpans === undefined
              ? []
              : [[operation.id, deletionSpans] as const],
          ),
        ),
        acceptedCommentIds: review.acceptedCommentIds,
      });
      const message = canonicalTrackedBatchFidelityError({
        review,
        createdCommentIds: new Set(
          trackedOperations.flatMap(({ commentId }) =>
            commentId === undefined ? [] : [commentId],
          ),
        ),
        retiredCommentIds: trackedOperations.flatMap(
          ({ retiredCommentIds }) => retiredCommentIds ?? [],
        ),
      });
      if (message !== null) {
        for (const { id } of trackedOperations)
          skip(id, "invalidResult", message);
        return result([], null, "refused");
      }
    }
    keepStandingRevisionReceipts({
      document: prepared.value.document,
      applied: appliedById,
    });
    const applied = batch.operations.flatMap(({ id }) => {
      const entry = appliedById.get(id);
      if (entry === undefined) return [];
      return [
        batch.dryRun
          ? {
              id,
              ...(entry.paragraphIdentity === undefined
                ? {}
                : { paragraphIdentity: entry.paragraphIdentity }),
              ...(entry.retiredCommentIds === undefined
                ? {}
                : { retiredCommentIds: entry.retiredCommentIds }),
              ...(entry.blockIds === undefined
                ? {}
                : { blockIds: entry.blockIds }),
            }
          : entry,
      ];
    });
    if (batch.dryRun) return result(applied, null);
    const startVersion = session.version;
    if (!this.options.publish(prepared.value)) {
      for (const { id } of applied) skip(id, "documentNotEditable");
      return result([], null);
    }
    const handle = {
      type: "documentOperationUndo",
      id: `canonical-${this.handleNamespace}-${String(this.nextHandle++)}`,
    } as const;
    this.handles.push({
      handle,
      version: session.version,
      startVersion,
      story,
    });
    const excess = this.handles.length - this.options.undoLimit;
    if (excess > 0) this.handles.splice(0, excess);
    const committed =
      this.options.getState(story) ??
      panic("A story the batch just committed to has no state.");
    return {
      ...result(applied, handle),
      paragraphs: changedFolioParagraphs({
        read: options.snapshot,
        after: this.options.snapshotState(committed),
        story: publicStory,
      }),
    };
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
    gainsFollower,
    keepsTablesApart,
    followsInsertedTable,
    keepsSectionMark,
    followsInsertedParagraph,
    precedesInsertedTable,
    bordersRemovedTable,
    precedesRemovedTable,
    batchRemovesTable,
    previousGainsFollower,
    blockBeforeJoin,
    tableBeforeGainsFollower,
    endsOnceAccepted,
    deletedRun,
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
      !gainsFollower &&
      following === null &&
      wordsJoinedIntoNone({
        doc,
        paragraphPos: paragraph.start - 1,
        noteReferences,
      }) !== null
    )
      return refusal("noopOperation");
    // A table before it, standing or put there by the batch, leaves it no
    // paragraph before it to end the list in its place.
    const previous = followsInsertedTable ? undefined : neighbour(before);
    // Tables pending deletion right before it, or that the batch removes,
    // past which the paragraph whose break a tracked deletion retires stands
    // (`paragraphPastPendingTables`).
    const pastPendingTables = followsInsertedTable
      ? undefined
      : neighbour(
          paragraphPastPendingTables(
            doc.resolve(paragraph.start - 1),
            batchRemovesTable,
          ),
        );
    // Directly, tables the batch removes are gone when it runs: the
    // paragraph past them is the one before it then.
    const pastDeletedTables = followsInsertedTable
      ? undefined
      : neighbour(
          paragraphPastTables(
            doc.resolve(paragraph.start - 1),
            batchRemovesTable,
          ),
        );
    // A tracked deletion's comment covers the deleted paragraph's words.
    const commentFrom = projection.addressAt(paragraph.start);
    const commentTo = projection.addressAt(end);
    if (commentFrom.isErr() || commentTo.isErr())
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    // Ending a section before a table or a content control, with a paragraph
    // before it, the paragraph keeps its mark and with it its section break,
    // as the direct deletion's join leaves it: tracked, the deletion takes
    // its words and the mark of the paragraph before, which accepting joins
    // into it, as it does for a container's final paragraph.
    // A table the batch removes is no block it stays before: past that
    // table it stands before a paragraph, and goes with its break as it
    // does there.
    const endsSectionBeforeRemovedTable =
      precedesRemovedTable &&
      paragraph.node.attrs["_sectionProperties"] != null &&
      operation.moveId === undefined;
    // Paragraphs already pending whole deletion are gone once this one is
    // accepted too (`sectionEndDeletionAsItRuns`).
    const standingBefore = tracked
      ? nodeBeforePendingDeletions(doc.resolve(paragraph.start - 1))
      : before;
    const previousStanding = followsInsertedTable
      ? undefined
      : neighbour(standingBefore);
    // The paragraph before it is the one that stands there when the deletion
    // runs, whichever the batch inserts or deletes there
    // (`sectionEndDeletionAsItRuns`).
    const joinsIntoSectionMark =
      keepsSectionMark &&
      !keepsTablesApart &&
      (followsInsertedParagraph ||
        (previousStanding !== undefined &&
          (previousGainsFollower ||
            previousStanding.node.attrs["_sectionProperties"] == null)));
    const keepsSectionBreakBeforeBlock = tracked && joinsIntoSectionMark;
    // After a block, no paragraph can take that mark over: it keeps the mark
    // and loses its words, as deleting it directly does.
    const staysForSectionMark =
      keepsSectionMark &&
      !followsInsertedParagraph &&
      (followsInsertedTable ||
        (standingBefore !== null && standingBefore.type.name !== "paragraph"));
    const tracking = (
      resolved: Omit<
        Extract<PreparedOperation, { type: "plain" }>,
        "type" | "operation"
      >,
    ): Result<PreparedOperation, CanonicalPublicOperationResolutionError> =>
      Result.ok({
        ...(operation.comment === undefined
          ? { type: "plain", operation, ...resolved }
          : {
              type: "commented",
              operation,
              comment: {
                text: operation.comment.text,
                from: commentFrom.value,
                to: commentTo.value,
              },
              ...resolved,
            }),
        ...(joinsIntoSectionMark ? { keepsSectionBreak: true as const } : {}),
      });
    // Nothing stands before it but the paragraph the batch puts there, which
    // runs first.
    if (joinsIntoSectionMark && previous === undefined)
      return tracking({
        intents: [
          {
            type: "deleteParagraphs",
            story: projectionStory,
            blockIds: [paragraph.blockId],
          },
        ],
        normalizations: [],
        from: paragraph.start,
        to: end,
        followsTableInsertion: true,
      });
    // Before a table, tracked, the paragraph's own mark is the one deleted,
    // which a text range cannot say: the block deletion records it, as it
    // records a move's source, which the batch pairs before compiling.
    // So does a deletion the paragraph after it survives, by identity: an
    // insertion before that paragraph in the same batch leaves it in place.
    // With no paragraph after it, one the batch inserts beside it applies
    // first at one position: after it, that paragraph then follows it;
    // tracked, before it, the deletion finds it by identity there too, and
    // the inserted paragraph's own pending mark joins it. A move's halves do
    // the same, so no mark is left on the container's final paragraph.
    // Before a table, a paragraph whose own mark is a pending insertion and
    // that holds words of the original keeps that mark: tracked, the deletion
    // takes its words only, and rejecting the insertion later runs them into
    // the table as it would have. A paragraph the insertion added whole goes
    // with it, as the block deletion takes it. One that ends a section keeps
    // its mark as above. Where the block deletion can
    // record the deletion beside that insertion, it does, as the batch runs
    // (`addedMarkBeforeTableAsItRuns`).
    // Between two tables (`keepsTablesApart`), the deletion takes the words
    // and leaves the mark in every mode: directly the paragraph stays, empty,
    // and accepting the tracked deletion keeps it, so the tables stay apart.
    // After a block and before another, one that ends a section does too.
    if (
      operation.moveId === undefined &&
      !gainsFollower &&
      (keepsTablesApart ||
        (tracked && staysForSectionMark) ||
        (tracked &&
          !keepsSectionBreakBeforeBlock &&
          // A table after it, standing or put there by the batch first.
          (after?.type.name === "table" || precedesInsertedTable) &&
          isInsertedPPrMark(paragraph.node.attrs["pPrMark"]) &&
          holdsOriginalWords(paragraph.node)))
    ) {
      const start = paragraph.start;
      if (start === end) return refusal("noopOperation");
      const from = projection.addressAt(start);
      const to = projection.addressAt(end);
      if (from.isErr() || to.isErr())
        return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
      return tracking({
        intents: [
          { type: "replaceText", from: from.value, to: to.value, text: "" },
        ],
        normalizations: [],
        from: start,
        to: end,
        ...(keepsTablesApart ? { keepsTablesApart: true as const } : {}),
      });
    }
    // At a final join destination, tracked, the block deletion names the
    // destination itself, which still supplies the container's last mark: a
    // range from the paragraph before would read offsets the batch's edits of
    // the joined words move.
    // The intent collects deleted marks. Move-source marks belong to
    // their paired move and their words stay under that move's review.
    // Claimed from the paragraph before the join, it runs after a paragraph
    // the batch puts right before the join and retires that one's break.
    const deletesFinalJoin =
      after === null &&
      tracked &&
      !suggested &&
      previous?.source.pPrMark?.kind === "del" &&
      !isDeletedPPrMark(paragraph.node.attrs["pPrMark"]);
    if (
      !keepsSectionBreakBeforeBlock &&
      (next !== undefined ||
        gainsFollower ||
        deletesFinalJoin ||
        endsSectionBeforeRemovedTable ||
        (tracked && (after !== null || operation.moveId !== undefined)))
    ) {
      const intents: EditorIntent[] = [
        {
          type: "deleteParagraphs",
          story: projectionStory,
          blockIds: [paragraph.blockId],
        },
      ];
      // A move's source ending its block list after paragraphs the batch
      // deletes retires the break before them, as a plain deletion there
      // does, and runs in the same order beside them. So does a deletion with
      // only paragraphs after it that pending deletions already take.
      const retiresBefore =
        tracked &&
        ((operation.moveId !== undefined &&
          next === undefined &&
          after === null) ||
          endsOnceAccepted ||
          deletesFinalJoin) &&
        !gainsFollower &&
        previous !== undefined;
      const retiresRun = retiresBefore && !noDeletedRunBefore(deletedRun);
      let from = paragraph.start;
      if (retiresRun)
        from =
          deletedRun.type === "bounded" || deletedRun.type === "pastTables"
            ? deletedRun.claimFrom
            : previous.start;
      // Run after the insertion beside the paragraph that stays before the
      // join. A paragraph already pending whole deletion cannot order it.
      else if (
        previousGainsFollower &&
        (deletesFinalJoin || (retiresBefore && endsOnceAccepted))
      )
        from = neighbour(blockBeforeJoin)?.start ?? paragraph.start;
      const runCarrier =
        retiresRun &&
        (deletedRun.type === "kept" || deletedRun.type === "runStart")
          ? deletedRun.type
          : undefined;
      return tracking({
        intents,
        normalizations: [],
        from,
        to: end,
        ...(runCarrier === undefined
          ? {}
          : {
              retiresRunBreak: {
                carrier: runCarrier,
                block: paragraph.start - 1,
              },
            }),
        ...(after === null && !gainsFollower
          ? {}
          : { removesParagraphBeforeBlock: true }),
        // A paragraph follows it now; the batch may delete that one first.
        ...(!tracked && next !== undefined && !gainsFollower
          ? { mayEndContainer: true as const }
          : {}),
      });
    }
    let range: { from: number; to: number };
    // Removed directly, a paragraph no paragraph follows loses its words and
    // then joins the paragraph before it, whose properties it keeps; the
    // joined paragraph is the one whose mark remains, this one, as accepting
    // the tracked deletion leaves it. With none before it, it only loses its
    // words.
    if (!tracked) {
      // Before a table or another block, first in its container or after a
      // paragraph or a block, it goes whole, as accepting its tracked
      // deletion removes it: what stands before it keeps its own mark, and
      // with it any section break. A section break of its own is resolved by
      // the join below, after a paragraph that ends no section; after one
      // that does, it goes with its mark, as accepting the tracked deletion
      // takes it (`keepsSectionBreakBeforeBlock`). Between two tables it
      // stays, unless the batch removes one, so they do not meet.
      // Block-level range boundaries hold nothing: the blocks past them
      // decide.
      const blockBefore = nodeBeforeBoundaries(
        doc.resolve(paragraph.start - 1),
      );
      const betweenTables =
        blockBefore?.type.name === "table" &&
        nodePastBoundaries(doc.resolve(end + 1))?.type.name === "table";
      if (
        after !== null &&
        !joinsIntoSectionMark &&
        (!followsInsertedTable || precedesRemovedTable) &&
        (blockBefore === null ||
          ((!betweenTables || bordersRemovedTable) &&
            (paragraph.node.attrs["_sectionProperties"] == null ||
              previousStanding?.node.attrs["_sectionProperties"] != null)))
      )
        return tracking({
          intents: [
            {
              type: "deleteParagraphs",
              story: projectionStory,
              blockIds: [paragraph.blockId],
            },
          ],
          normalizations: [],
          from: paragraph.start,
          to: end,
          removesParagraphBeforeBlock: true,
        });
      const own = (
        from: number,
        to: number,
      ): Result<EditorIntent[], CanonicalPublicOperationResolutionError> => {
        const start = projection.addressAt(from);
        const stop = projection.addressAt(to);
        return start.isErr() || stop.isErr()
          ? refusal("unsupportedBlock", undefined, INVALID_REQUEST)
          : Result.ok(
              from === to
                ? []
                : [
                    {
                      type: "replaceText",
                      from: start.value,
                      to: stop.value,
                      text: "",
                    },
                  ],
            );
      };
      // A paragraph the batch puts after the table before it stands before
      // it when the deletion runs: it joins that one then, as deleting it
      // after that insertion does.
      if (previous === undefined && after === null && tableBeforeGainsFollower)
        return tracking({
          intents: [
            {
              type: "deleteParagraphs",
              story: projectionStory,
              blockIds: [paragraph.blockId],
            },
          ],
          normalizations: [],
          from: paragraph.start,
          to: end,
          mayEndContainer: true,
          followsTableInsertion: true,
        });
      // The note's automatic marker is protected text but can travel with
      // the paragraph join. Clearing it first would refuse the whole edit.
      const markerWithoutText =
        after === null &&
        previous !== undefined &&
        projectionStory !== OP_STORIES.MAIN &&
        (projectionStory.kind === "footnote" ||
          projectionStory.kind === "endnote") &&
        !paragraphHoldsContent(paragraph.source);
      const cleared = markerWithoutText
        ? Result.ok([])
        : own(paragraph.start, end);
      if (cleared.isErr()) return cleared;
      const intents: EditorIntent[] = [...cleared.value];
      // After tables the batch removes, and paragraphs that go between, it
      // joins the paragraph before them, claimed from there so it runs once
      // they are gone.
      const joined =
        deletedRun.type === "pastTables"
          ? projection.paragraphStartingAt(deletedRun.claimFrom - 1)
          : pastDeletedTables;
      if (
        (previous === undefined || deletedRun.type === "pastTables") &&
        after === null &&
        joined !== undefined &&
        operation.moveId === undefined
      ) {
        intents.push({
          type: "joinParagraphs",
          story: projectionStory,
          blockId: joined.blockId,
          nextBlockId: paragraph.blockId,
          survivor: directJoinSurvivor({ laterMarkRemains: true }),
        });
        return tracking({
          intents,
          normalizations: [],
          from: joined.start,
          to: end,
        });
      }
      // The paragraph before it takes over: before a table or a content
      // control the deleted paragraph's mark goes with it, and the one before
      // it keeps its identity (`directJoinSurvivor`), unless that mark ends a
      // section: it stays with its break, as accepting the tracked deletion
      // leaves it. Collapsing a run the batch deletes back to its start, it
      // joins the run's first paragraph, whose words that one's deletion
      // then clears.
      const collapsesRunStart =
        previous !== undefined && deletedRun.type === "runStart";
      if (previous !== undefined)
        intents.push({
          type: "joinParagraphs",
          story: projectionStory,
          blockId: previous.blockId,
          nextBlockId: paragraph.blockId,
          survivor: directJoinSurvivor({
            laterMarkRemains:
              after === null ||
              paragraph.node.attrs["_sectionProperties"] != null,
          }),
        });
      if (intents.length === 0) return refusal("noopOperation");
      let joinOrder = {};
      if (collapsesRunStart) joinOrder = { collapsesRunStart: true as const };
      // After the insertion before the run and the run's deletions, it joins
      // the paragraph that then stands there.
      else if (previous !== undefined && deletedRun.type === "bounded")
        joinOrder = { from: deletedRun.claimFrom };
      else if (previous !== undefined && previousGainsFollower)
        joinOrder = { joinsParagraphBefore: true as const };
      return Result.ok({
        type: "plain" as const,
        operation,
        intents,
        normalizations: [],
        from: previous === undefined ? paragraph.start : previous.start,
        to: end,
        ...joinOrder,
        ...(joinsIntoSectionMark ? { keepsSectionBreak: true as const } : {}),
      });
    } else if (
      deletedRun.type === "pastTables" ||
      (previous !== undefined && deletedRun.type === "bounded")
    ) {
      // The batch deletes the paragraphs right before it and inserts a block
      // that then stands before them, or tables that go stand there. Claimed
      // from before that insertion, those tables and the run's deletions, the
      // block deletion runs after them and retires the break before the run as
      // it stands then: the inserted paragraph's, whose properties this
      // paragraph takes, the one before the tables, or none after a table, as
      // one at a time.
      return tracking({
        intents: [
          {
            type: "deleteParagraphs",
            story: projectionStory,
            blockIds: [paragraph.blockId],
          },
        ],
        normalizations: [],
        from: deletedRun.claimFrom,
        to: end,
      });
    } else if (
      previous !== undefined &&
      (deletedRun.type === "kept" || deletedRun.type === "runStart")
    ) {
      // The batch deletes the paragraphs right before it. With a kept one
      // before them, it runs after their deletions and retires the break
      // before them; back to the container's start or a table, it runs
      // before the first one's deletion and retires that one's break, as it
      // does one at a time once the others are pending.
      return tracking({
        intents: [
          {
            type: "deleteParagraphs",
            story: projectionStory,
            blockIds: [paragraph.blockId],
          },
        ],
        normalizations: [],
        from: previous.start,
        to: end,
        retiresRunBreak: {
          carrier: deletedRun.type,
          block: paragraph.start - 1,
        },
      });
    } else if (previous !== undefined) {
      // Paragraphs a pending deletion already takes whole, words and mark,
      // stand between it and the break the deletion retires: that is the
      // break before them, as accepting them would leave it.
      let retiring = previous;
      for (;;) {
        if (
          !markGoesWhenAccepted(retiring.node.attrs["pPrMark"]) ||
          paragraphContentOf(retiring.node, "accepted")
        )
          break;
        const earlier = neighbour(
          nodeBeforeBoundaries(doc.resolve(retiring.start - 1)),
        );
        if (earlier === undefined) break;
        retiring = earlier;
      }
      const boundariesBefore =
        doc.resolve(paragraph.start - 1).nodeBefore !== before;
      // The block deletion retires that break and gives this paragraph the
      // words' properties, which a text range over the joined marks cannot,
      // and keeps any block-level boundaries standing before it intact.
      // Ending a section before a block, the paragraph keeps its own mark
      // and break (`keepsSectionBreakBeforeBlock`), which the block deletion
      // would take there: the range takes the mark before it, past the
      // boundaries between, which stay where they stand while it is pending.
      if (
        retiring !== previous ||
        (boundariesBefore && !keepsSectionBreakBeforeBlock)
      )
        return tracking({
          intents: [
            {
              type: "deleteParagraphs",
              story: projectionStory,
              blockIds: [paragraph.blockId],
            },
          ],
          normalizations: [],
          from: retiring.start,
          to: end,
        });
      range = {
        from: previous.start + previous.node.content.size,
        to: end,
      };
      // A paragraph the batch puts right after the one before it is the one
      // whose break this deletion retires: claimed from the start of the
      // paragraph before, the deletion runs after that insertion, as the
      // direct deletion's join does. A run the batch deletes before it is
      // `retiresRunBreak`'s.
      if (previousGainsFollower && noDeletedRunBefore(deletedRun)) {
        const from = projection.addressAt(range.from);
        const to = projection.addressAt(end);
        if (from.isErr() || to.isErr())
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        return tracking({
          intents: [
            { type: "replaceText", from: from.value, to: to.value, text: "" },
          ],
          normalizations: [],
          from: previous.start,
          to: end,
          retiresBreakBefore: true,
        });
      }
    }
    // After tables other deletions take whole, every row, with a paragraph
    // before them that has no pending mark or section break, the block
    // deletion retires that paragraph's break in a join that waits on those
    // deletions, as deleting it once they are accepted does.
    else if (
      after === null &&
      !gainsFollower &&
      !tableBeforeGainsFollower &&
      operation.moveId === undefined &&
      pastPendingTables !== undefined &&
      pastPendingTables.source.pPrMark === undefined &&
      pastPendingTables.source.sectionProperties === undefined
    )
      return tracking({
        intents: [
          {
            type: "deleteParagraphs",
            story: projectionStory,
            blockIds: [paragraph.blockId],
          },
        ],
        normalizations: [],
        from: pastPendingTables.start,
        to: end,
      });
    // After a table, or as the only paragraph of its container, the
    // paragraph ends its block list for good: it keeps its mark and loses its
    // words, as a tracked deletion of the whole paragraph leaves it and as
    // deleting it directly does.
    else {
      // Unless the batch puts a paragraph after that table: standing before
      // it when the deletion runs, that one's break is the one it retires.
      if (after === null && tableBeforeGainsFollower) {
        const from = projection.addressAt(paragraph.start);
        const to = projection.addressAt(end);
        if (from.isErr() || to.isErr())
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        return tracking({
          intents: [
            { type: "replaceText", from: from.value, to: to.value, text: "" },
          ],
          normalizations: [],
          from: paragraph.start,
          to: end,
          retiresBreakBefore: true,
          followsTableInsertion: true,
        });
      }
      // Tables the batch removes go outright where their rows are the
      // author's own pending insertion, and otherwise stand until accepted:
      // only the document as the deletion runs tells, so it runs after them
      // and retires the break before it there, if a paragraph's.
      if (
        after === null &&
        !gainsFollower &&
        operation.moveId === undefined &&
        pastPendingTables !== undefined
      ) {
        const from = projection.addressAt(paragraph.start);
        const to = projection.addressAt(end);
        if (from.isErr() || to.isErr())
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        return tracking({
          intents: [
            { type: "replaceText", from: from.value, to: to.value, text: "" },
          ],
          normalizations: [],
          from: pastPendingTables.start,
          to: end,
          retiresBreakBefore: true,
        });
      }
      const start = paragraph.start;
      if (start === end) return refusal("noopOperation");
      range = { from: start, to: end };
    }
    const from = projection.addressAt(range.from);
    const to = projection.addressAt(range.to);
    if (from.isErr() || to.isErr())
      return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
    const intents: EditorIntent[] = [
      { type: "replaceText", from: from.value, to: to.value, text: "" },
    ];
    return tracking({
      intents,
      normalizations: [],
      from: Math.min(range.from, paragraph.start),
      to: Math.max(range.to, end),
    });
  }

  /**
   * An operation resolved against its story. One naming the filler of a
   * block the source leaves empty is first restated beside that block.
   */
  private resolve(options: ResolveCanonicalPublicOperationOptions) {
    const restated = this.restatedBesideEmptyControl(options);
    if (restated.isErr()) return Result.err(restated.error);
    const { operation, listStart } = restated.value;
    return this.resolveOperation({
      ...options,
      operation,
      ...(listStart === undefined ? {} : { listStart }),
    });
  }

  /**
   * `operation`, or, where it names the filler of a block the source leaves
   * empty (`emptyControlOfFiller`), the same insertion beside that block,
   * with the start of its list where that is where it goes; any other
   * operation on the filler is refused, as is one whose precondition the
   * filler, which holds no words, does not meet.
   */
  private restatedBesideEmptyControl({
    operation,
    options,
    story,
    liveProjection,
    skipSnapshotCheck,
  }: ResolveCanonicalPublicOperationOptions): Result<
    Pick<ResolveCanonicalPublicOperationOptions, "operation" | "listStart">,
    CanonicalPublicOperationResolutionError
  > {
    const blockId =
      operation.type === "replaceRange" ||
      operation.type === "formatRange" ||
      operation.type === "commentOnRange"
        ? operation.range.blockId
        : operation.blockId;
    const anchor = Object.hasOwn(options.snapshot.anchors, blockId)
      ? options.snapshot.anchors[blockId]
      : undefined;
    const projection =
      liveProjection !== undefined
        ? Result.ok(liveProjection)
        : this.options.session.projectStory(story);
    if (
      (!skipSnapshotCheck && anchor === undefined) ||
      projection.isErr() ||
      projection.value.paragraph(blockId) !== undefined
    )
      return Result.ok({ operation });
    const doc = projection.value.doc;
    const control = emptyControlOfFiller(doc, blockId);
    if (control === undefined) return Result.ok({ operation });
    const refusal: ResolutionRefusal = (reason, message, ground) =>
      Result.err(
        new CanonicalPublicOperationResolutionError({
          reason,
          message: message ?? `The operation was refused: ${reason}.`,
          detail: message,
          ...(ground === undefined ? {} : { ground }),
        }),
      );
    if (!skipSnapshotCheck) {
      const filler = doc.nodeAt(control.before + 1);
      const fillerHash =
        filler === null
          ? panic("An empty control holds its filler paragraph.")
          : blockContentHash(filler, editingBookmarksOf(doc));
      if (
        operation.precondition &&
        fillerHash !== operation.precondition.blockContentHash
      )
        return refusal("preconditionFailed");
      if (anchor !== undefined && fillerHash !== anchor.contentHash)
        return refusal("changedBlock");
    }
    const beside = besideEmptyControl({
      operation,
      control,
      projection: projection.value,
    });
    switch (beside.type) {
      case "refused":
        return refusal("unsupportedBlock", beside.message, INVALID_REQUEST);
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
  }

  private resolveOperation({
    operation,
    requestedInsertion,
    listStart,
    options,
    story,
    diff,
    tracked,
    suggested,
    mintList,
    besideDeletions,
    batchComments,
    liveProjection,
    liveDocument,
    liveNoteReferences,
    liveReservedBlockIds,
    skipSnapshotCheck,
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
    const anchor = Object.hasOwn(options.snapshot.anchors, blockId)
      ? options.snapshot.anchors[blockId]
      : undefined;
    const projection =
      liveProjection !== undefined
        ? Result.ok(liveProjection)
        : this.options.session.projectStory(story);
    if ((!skipSnapshotCheck && !anchor) || projection.isErr())
      return refusal("missingBlock");
    const doc = projection.value.doc;
    const sourceDocument =
      liveDocument ?? readModel(this.options.session.document);
    const paragraph = projection.value.paragraph(blockId);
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
    const noteReferences =
      liveNoteReferences ?? collectNoteReferenceLabels(doc);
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
    if (!skipSnapshotCheck) {
      const hash = blockContentHash(paragraph.node, editingBookmarksOf(doc));
      if (
        operation.precondition &&
        hash !== operation.precondition.blockContentHash
      )
        return refusal("preconditionFailed");
      if (anchor !== undefined && hash !== anchor.contentHash)
        return refusal("changedBlock");
    }
    // A paragraph put in the cell of a row or cell pending deletion goes with
    // it once that deletion is accepted, as text written there would
    // (`pendingDeletion`): the requested place does not survive acceptance.
    if (
      staysInAnchorCell({
        operation,
        doc: projection.value.doc,
        anchor: paragraph,
      }) &&
      inDeletedTablePart(projection.value.doc, paragraph.start - 1)
    )
      return refusal(
        "pendingDeletion",
        'The anchor\'s table row or cell is pending deletion, and a paragraph put in that cell goes with it once the deletion is accepted. Reject that deletion first, or put the paragraph beside the table with tablePlacement: "besideTable".',
      );
    // A paragraph no paragraph follows, deleted directly by the same batch:
    // before it and after it are one place once it is gone, and after it,
    // the deletion keeps a paragraph to remove it by identity. A tracked
    // deletion leaves the paragraph in place, so its sides stay apart, and it
    // removes the paragraph by identity once the insertion beside it applies.
    const blockAfter = doc.resolve(positionAfter(paragraph, doc)).nodeAfter;
    const preservesRangeOrder = (
      source: ProjectedParagraph,
      after: PMNode | null,
    ): boolean => {
      if (tracked || after?.type.name !== "table") return false;
      const located = locateParagraphThroughTextBoxes(
        sourceDocument,
        story,
        source.blockId,
      );
      return (
        located !== undefined && retainsBoundariesOnTableSideDeletion(located)
      );
    };
    // Applied directly, a table the batch puts right after it leaves no
    // paragraph following it (`tableLandsAfter`).
    const followed =
      blockAfter?.type.name === "paragraph" &&
      (tracked ||
        !tableLandsAfter({
          paragraph,
          projection: projection.value,
          noteReferences,
          besideDeletions,
        }));
    // Tracked, the paragraphs right before it a pending deletion takes whole
    // go on acceptance: the block before them is the one before it.
    const gone =
      tracked && !suggested ? goneWholeBefore(doc, paragraph.start - 1) : [];
    // A merge of the batch that joins one on with a separator leaves it
    // words, as do blocks the batch puts after it.
    const keptByMerge = new Set(
      options.batch.operations.flatMap((other) =>
        other.type === "mergeBlockWithNext" && (other.separator ?? "") !== ""
          ? [other.blockId]
          : [],
      ),
    );
    const goneStop = gone.findIndex(
      (id) =>
        keptByMerge.has(id) ||
        besideDeletions.tables.after.has(id) ||
        besideDeletions.paragraphsAfter.has(id),
    );
    if (goneStop >= 0) gone.splice(goneStop);
    const opening = gone.some((id) => besideDeletions.deleted.has(id))
      ? undefined
      : gone.at(-1);
    const joinStart =
      (opening === undefined
        ? undefined
        : projection.value.paragraph(opening)?.start) ?? paragraph.start;
    const blockBefore = nodeBeforeBoundaries(doc.resolve(joinStart - 1));
    const previousId: unknown =
      blockBefore?.type.name === "paragraph"
        ? blockBefore.attrs["paraId"]
        : undefined;
    // A container's last paragraph, as accepting leaves it, is deleted once
    // the batch's blocks before it stand (`lastPutBetween`).
    const endsContainer =
      blockAfter === null ||
      (tracked && followersGoOnAcceptance(doc, positionAfter(paragraph, doc)));
    const lastPutBefore = (before: unknown) =>
      lastPutBetween({
        besideDeletions,
        before,
        blockId,
        opening,
        endsContainer,
        inputOrder: options.batch.operations,
      });
    // Find the tables that will actually border the deleted paragraph.
    // A run of removed tables can expose another table behind it.
    const batchRemovesTable = (block: PMNode): boolean => {
      if (
        besideDeletions.tables.deleted.size > 0 &&
        tableParagraphIds(block).some((id) =>
          besideDeletions.tables.deleted.has(id),
        )
      )
        return true;
      const rows = besideDeletions.tables.deletedRows.get(block);
      if (rows === undefined) return false;
      return tracked
        ? tableGoes(block, { mode: "accept", deletedRows: rows })
        : rows.size === block.childCount;
    };
    const tableWillBeRemoved = (block: PMNode): boolean =>
      block.type.name === "table" &&
      ((tracked && tableGoes(block, { mode: "accept" })) ||
        batchRemovesTable(block));
    // A paragraph that ends a section right before a table or a content
    // control keeps its mark, and the break on it, when its words go: a block
    // the batch puts before it stays before it, and takes the mark over.
    const marksSectionEnd = (source: ProjectedParagraph): boolean => {
      if (source.node.attrs["_sectionProperties"] == null) return false;
      const follower = nodePastBoundaries(
        doc.resolve(source.start - 1 + source.node.nodeSize),
      );
      const firstAfter = besideDeletions
        .placedBeside(source.blockId)
        .find((placed) => placementSide(placed) === "after");
      return (
        follower !== null &&
        follower.type.name !== "paragraph" &&
        !tableWillBeRemoved(follower) &&
        (firstAfter === undefined || placesTable(firstAfter))
      );
    };
    const resolveDeletedPlacement = () => {
      // `blockBefore` is read past the range boundaries before the join's
      // start: the walk back starts there too.
      let beforePos = joinStart - 1;
      for (
        let boundary = doc.resolve(beforePos).nodeBefore;
        boundary !== null && standsBesideBlocks(boundary);
        boundary = doc.resolve(beforePos).nodeBefore
      )
        beforePos -= boundary.nodeSize;
      let afterPos = positionAfter(paragraph, doc);
      let before = blockBefore;
      let after = blockAfter;
      const idOf = (block: PMNode | null): unknown =>
        block?.type.name === "paragraph" ? block.attrs["paraId"] : undefined;
      // A paragraph whose break a pending deletion already takes goes whole
      // once accepted when it keeps no words, or the batch deletes them:
      // keeping its break keeps nothing between the tables, so the paragraph
      // after it borders what stands before it.
      const goesWithItsBreak = (block: PMNode): boolean => {
        const id = idOf(block);
        return (
          typeof id === "string" &&
          block.attrs["_sectionProperties"] == null &&
          (goesWholeOnAcceptance(block) ||
            (markGoesWhenAccepted(block.attrs["pPrMark"]) &&
              besideDeletions.deleted.has(id))) &&
          besideDeletions.placedBeside(id).length === 0
        );
      };
      // Block-level range boundaries hold nothing: the blocks past them
      // border it. A pending whole deletion also cannot divide the tables
      // once accepted, unless this batch puts a block in its gap.
      while (
        before !== null &&
        (standsBesideBlocks(before) ||
          tableWillBeRemoved(before) ||
          goesWithItsBreak(before))
      ) {
        beforePos -= before.nodeSize;
        before = doc.resolve(beforePos).nodeBefore;
      }
      while (after !== null && standsBesideBlocks(after)) {
        afterPos += after.nodeSize;
        after = doc.resolve(afterPos).nodeAfter;
      }
      while (after !== null && tableWillBeRemoved(after)) {
        const beyond = doc.resolve(afterPos + after.nodeSize).nodeAfter;
        // Past a table only a pending deletion takes, a paragraph the batch
        // deletes too leaves this one closing what remains: it still stands
        // between the tables as the batch runs.
        if (
          !batchRemovesTable(after) &&
          beyond?.type.name === "paragraph" &&
          typeof beyond.attrs["paraId"] === "string" &&
          besideDeletions.deleted.has(beyond.attrs["paraId"])
        )
          break;
        afterPos += after.nodeSize;
        after = beyond;
      }
      // A table the batch puts before the paragraph after borders it as one
      // standing there does. One put after the paragraph before lands after
      // the deletion, unless one is put before it too (`lastPutBetween`).
      // A paragraph the batch deletes whole with nothing put before it goes
      // first (from the last paragraph back): what follows it then borders
      // this one. A pending deletion can already take that paragraph whole.
      const tableOrOneBefore = (block: PMNode | null): boolean => {
        // Each deleted paragraph walked through settles once a pass, so a
        // run of deletions reads its follower once, not once per deletion.
        const settled = deletedRunFollowersOf(besideDeletions, tracked);
        const visited: string[] = [];
        const settle = (result: boolean) => {
          for (const id of visited) settled.set(id, result);
          return result;
        };
        let current = block;
        for (;;) {
          if (current === null) return settle(false);
          if (current.type.name === "table") return settle(true);
          const id = idOf(current);
          if (typeof id !== "string") return settle(false);
          if (
            tableLandsBeside({
              blockId: id,
              side: "before",
              projection: projection.value,
              noteReferences,
              besideDeletions,
            })
          )
            return settle(true);
          const deletedByBatch = besideDeletions.deleted.has(id);
          let addedMarkGoes = false;
          if (
            tracked &&
            deletedByBatch &&
            isInsertedPPrMark(current.attrs["pPrMark"])
          ) {
            const located = locateParagraphThroughTextBoxes(
              sourceDocument,
              story,
              id,
            );
            const blocks = located?.blocks ?? [];
            const index = located?.index ?? -1;
            const sourceParagraph = blocks[index];
            const sourceFollowing = blocks[index + 1];
            // Before a table, the deletion takes a paragraph it added whole
            // with its mark, as it takes another author's addition's mark.
            addedMarkGoes =
              sourceFollowing?.type === "paragraph" ||
              (sourceFollowing?.type === "table" &&
                !holdsOriginalWords(current)) ||
              addedMarkDeletedBeforeTable(
                sourceParagraph?.type === "paragraph"
                  ? sourceParagraph
                  : undefined,
                sourceFollowing,
                options.author ?? "AI",
              );
          }
          const deletion = deletedByBatch
            ? projection.value.paragraph(id)
            : undefined;
          // A pending deletion takes a paragraph whole in either mode, as
          // `goesWithItsBreak` reads the paragraphs before this one.
          const pendingTakes =
            current.attrs["_sectionProperties"] == null &&
            goesWholeOnAcceptance(current);
          const goesWhole =
            pendingTakes ||
            (tracked
              ? current.attrs["_sectionProperties"] == null &&
                // The batch takes its words; a mark a pending deletion
                // already takes goes with them.
                deletedByBatch &&
                (current.attrs["pPrMark"] == null ||
                  markGoesWhenAccepted(current.attrs["pPrMark"]) ||
                  addedMarkGoes)
              : deletion !== undefined && !marksSectionEnd(deletion));
          if (!goesWhole) return settle(false);
          const known = settled.get(id);
          if (known !== undefined) return settle(known);
          visited.push(id);
          const beside = besideDeletions.placedBeside(id);
          if (beside.some((placed) => placementSide(placed) === "before"))
            return settle(false);
          const firstAfter = beside.find(
            (placed) => placementSide(placed) === "after",
          );
          if (firstAfter !== undefined) return settle(placesTable(firstAfter));
          const deleted = projection.value.paragraph(id);
          if (deleted === undefined) return settle(false);
          let pos = positionAfter(deleted, doc);
          current = doc.resolve(pos).nodeAfter;
          while (
            current !== null &&
            (standsBesideBlocks(current) || tableWillBeRemoved(current))
          ) {
            pos += current.nodeSize;
            current = doc.resolve(pos).nodeAfter;
          }
        }
      };
      const follower = followed ? "paragraph" : "block";
      const beforeId = idOf(before);
      // A paragraph put into a pending join takes the incoming words. A
      // later table in that gap now stands right before the deletion, even
      // when the joining paragraph was never marked for whole deletion.
      const joinStopped =
        goneStop >= 0 ||
        (typeof beforeId === "string" &&
          besideDeletions.paragraphsAfter.has(beforeId));
      // An inserted break still belongs to the tracked split: a table in
      // that join does not make the split paragraph a permanent divider.
      const readsThroughJoin =
        after !== null &&
        (!joinStopped || isInsertedPPrMark(paragraph.node.attrs["pPrMark"])) &&
        before?.type.name === "paragraph" &&
        isDeletedPPrMark(before.attrs["pPrMark"]) &&
        paragraph.source.formatting === undefined;
      return deletedParagraphPlacement({
        beside: besideDeletions.placedBeside(blockId),
        lastBefore: lastPutBefore(readsThroughJoin ? undefined : beforeId),
        firstAfter: besideDeletions.firstBetween(blockId, idOf(after)),
        tableBefore: before?.type.name === "table",
        tableAfter: tableOrOneBefore(after),
        after: blockAfter === null ? "none" : follower,
        keepsSectionMark: marksSectionEnd(paragraph),
        preservesRangeOrder: () => preservesRangeOrder(paragraph, blockAfter),
      });
    };
    const besideDeleted = besideDeletions.deleted.has(blockId)
      ? resolveDeletedPlacement()
      : undefined;
    const keepsTablesApart = besideDeleted?.type === "keepsTablesApart";
    if (isTableStructureOperation(operation))
      return resolveTableStructure({
        operation,
        paragraph,
        projection: projection.value,
        story,
        refusal,
        paragraphOf: (id) =>
          Object.hasOwn(options.snapshot.anchors, id)
            ? projection.value.paragraph(id)
            : undefined,
        notInTable,
        skipAlike,
        deleted: besideDeletions.deleted,
        template: options.tableTemplates?.get(operation.id),
        styles: () => createStyleEngine(sourceDocument.package.styles),
      });
    const staysInCell = staysInAnchorCell({
      operation,
      doc: projection.value.doc,
      anchor: paragraph,
    });
    // The paragraph right after the gap a block put after `place` lands in;
    // named by a cell's paragraph and not staying in its cell, it lands beside
    // the table instead: before the paragraph the batch deletes there, if any
    // (`landingBeside`).
    const nextAfterLanding = (place: ProjectedParagraph) =>
      staysInCell ||
      findOutermostTableBoundary(projection.value.doc, paragraph.start - 1) ===
        null
        ? projection.value.paragraphStartingAt(
            positionAfter(place, projection.value.doc),
          )
        : [...besideDeletions.deleted]
            .flatMap((id) => {
              const deleted = projection.value.paragraph(id);
              return deleted !== undefined &&
                besideDeletions
                  .placedBeside(id)
                  .some(
                    (placed) =>
                      placed.id === operation.id &&
                      placementSide(placed) === "before",
                  )
                ? [deleted]
                : [];
            })
            .at(0);
    if (
      operation.type === "insertTable" ||
      operation.type === "insertSignatureTable"
    ) {
      const landedEarlier = besideDeletions.landedEarlier(operation.id);
      const wordsWritten = besideDeletions.wordsWrittenEarlier(operation.id);
      // Put after the paragraph before one the direct batch deletes, it may
      // go after that one too (`movedPastDeletion`).
      const movedPast =
        tracked ||
        listStart !== undefined ||
        (operation.position ?? "after") !== "after"
          ? undefined
          : movedPastDeletion({
              operation,
              next: nextAfterLanding(
                besidePendingJoin({
                  side: "after",
                  paragraph,
                  projection: projection.value,
                  noteReferences,
                  landedEarlier,
                  wordsWritten,
                }).place,
              ),
              projection: projection.value,
              noteReferences,
              besideDeletions,
              inputOrder: options.batch.operations,
              preservesRangeOrder,
              keepsSectionMark: marksSectionEnd,
            });
      // Put before a paragraph the direct batch deletes behind a paragraph
      // put there, it goes after it with that paragraph.
      const besideDeletion =
        movedPast !== undefined ||
        (!tracked &&
          listStart === undefined &&
          besideDeleted?.type === "placedAfter" &&
          besideDeleted.operationIds.has(operation.id));
      let placedOperation: TableInsertion = operation;
      if (movedPast !== undefined)
        placedOperation = { ...operation, blockId: movedPast.blockId };
      else if (besideDeletion)
        placedOperation = { ...operation, position: "after" };
      const inserted = resolveTableInsertion({
        operation: placedOperation,
        ...(listStart === undefined ? {} : { listStart }),
        paragraph: movedPast ?? paragraph,
        projection: projection.value,
        story,
        noteReferences,
        refusal,
        skipAlike,
        template: options.tableTemplates?.get(operation.id),
        landedEarlier,
        blocksLandedEarlier: besideDeletions.blocksLandedEarlier(operation.id),
      });
      return besideDeletion && inserted.isOk()
        ? Result.ok({ ...inserted.value, besideDeletion: true as const })
        : inserted;
    }
    // Nothing stands before a list's start: no pending join reads the place,
    // and no paragraph the batch deletes is beside it.
    if (isBlockInsertion(operation) && listStart !== undefined)
      return resolveBlockInsertion({
        operation,
        listStart,
        paragraph,
        named: paragraph,
        formattingSource: paragraph,
        projection: projection.value,
        document: sourceDocument,
        noteReferences,
        story,
        mintList,
        refusal,
        skipAlike,
        staysInCell,
      });
    if (isBlockInsertion(operation)) {
      const landedEarlier = besideDeletions.landedEarlier(operation.id);
      const wordsWritten = besideDeletions.wordsWrittenEarlier(operation.id);
      const after =
        operation.type === "insertAfterBlock"
          ? placeAfter({
              paragraph,
              projection: projection.value,
              noteReferences,
              landedEarlier,
              wordsWritten,
            })
          : undefined;
      const movedPast =
        after === undefined || tracked
          ? undefined
          : movedPastDeletion({
              operation,
              next: nextAfterLanding(after.place),
              projection: projection.value,
              noteReferences,
              besideDeletions,
              inputOrder: options.batch.operations,
              preservesRangeOrder,
              keepsSectionMark: marksSectionEnd,
            });
      const besideDeletion =
        movedPast !== undefined ||
        (!tracked &&
          operation.type === "insertBeforeBlock" &&
          !followed &&
          besideDeletions.deleted.has(blockId) &&
          !keepsTablesApart &&
          !marksSectionEnd(paragraph) &&
          besideDeletions
            .placedBeside(blockId)
            .some(({ id }) => id === operation.id));
      // A container's final mark remains on a paragraph inserted before it.
      // Before a table or control, its own mark goes: insert after it first
      // so the block deletion has a following paragraph to receive its text
      // (`deletedParagraphPlacement`). Not one that lands elsewhere, beside
      // the table a cell's paragraph names.
      let insertion: BlockInsertion = operation;
      if (movedPast !== undefined)
        insertion = { ...operation, blockId: movedPast.blockId };
      else if (besideDeletion && besideDeleted?.type === "placedAfter")
        insertion = { ...operation, type: "insertAfterBlock" };
      const pastJoin =
        insertion.type === "insertBeforeBlock" &&
        (staysInCell ||
          findOutermostTableBoundary(
            projection.value.doc,
            paragraph.start - 1,
          ) === null)
          ? pastWordlessJoin({
              paragraph,
              projection: projection.value,
              noteReferences,
              landedEarlier,
              wordsWritten,
            })
          : undefined;
      if (pastJoin !== undefined)
        insertion = { ...operation, type: "insertAfterBlock" };
      // A paragraph put after one whose break a pending join removes goes
      // where `insertionAfterPendingBreak` puts it, and one put before a
      // paragraph goes before the join it is part of, in every mode: a
      // suggestion lands where the same tracked insertion does, so
      // accepting it leaves what the direct edit does.
      const placing = {
        paragraph,
        projection: projection.value,
        noteReferences,
        landedEarlier,
        wordsWritten,
      };
      let placed: BesidePendingJoin;
      // Moved past a deletion, it lands after the deleted paragraph but
      // copies the one it was put after, as it would there.
      if (movedPast !== undefined && after !== undefined)
        placed = { place: movedPast, formattingSource: after.formattingSource };
      else if (pastJoin !== undefined)
        placed = {
          place: pastJoin,
          formattingSource: lenderPastInsertions(
            pastJoin,
            paragraph,
            projection.value,
          ),
        };
      else if (insertion.type === "insertAfterBlock")
        placed = after ?? placeAfter(placing);
      else placed = besidePendingJoin({ ...placing, side: "before" });
      // A block the join would run into the words before it, or into a
      // table after it, waits for the join to be resolved.
      const gap =
        insertion.type === "insertAfterBlock"
          ? placed.place.start - 1 + placed.place.node.nodeSize
          : placed.place.start - 1;
      if (
        joinStopsAtTableAfter({
          insertedBlock: "paragraph",
          doc: projection.value.doc,
          paragraphPos: gap,
          noteReferences,
        })
      )
        return refusal(
          PENDING_JOIN_INSERTION_REFUSAL.reason,
          PENDING_JOIN_INSERTION_REFUSAL.message,
        );
      // The block beside the table determines where the insertion lands. Its
      // properties still come from the table-side paragraph the caller named.
      const named =
        requestedInsertion === undefined
          ? paragraph
          : (projection.value.paragraph(requestedInsertion.blockId) ??
            panic("A redirected insertion lost its source paragraph."));
      const formattingSource =
        requestedInsertion === undefined
          ? placed.formattingSource
          : (requestedInsertion.type === "insertAfterBlock"
              ? placeAfter({ ...placing, paragraph: named })
              : besidePendingJoin({
                  ...placing,
                  paragraph: named,
                  side: "before",
                })
            ).formattingSource;
      const inserted = resolveBlockInsertion({
        operation: insertion,
        paragraph: placed.place,
        named,
        formattingSource,
        projection: projection.value,
        document: sourceDocument,
        noteReferences,
        story,
        mintList,
        refusal,
        skipAlike,
        landedEarlier: besideDeletions.blocksLandedEarlier(operation.id),
        staysInCell,
      });
      if (!besideDeletion || inserted.isErr()) return inserted;
      return Result.ok({
        ...inserted.value,
        besideDeletion: true as const,
        ...(insertion.type === operation.type
          ? {}
          : { orderedAt: paragraph.start }),
      });
    }
    if (operation.type === "setBlockParagraphProperties")
      return resolveParagraphProperties({
        operation,
        paragraph,
        projection: projection.value,
        mintList,
        refusal,
      });
    if (operation.type === "deleteBlock") {
      // Applied directly, a table put after it lands first and brings the
      // paragraph that closes its container, as a paragraph put after it
      // follows it: the deletion then removes it, as one at a time.
      const keepsSectionMark =
        operation.moveId === undefined && marksSectionEnd(paragraph);
      const gainsFollower =
        !followed &&
        !keepsSectionMark &&
        (besideDeletions.insertedBeside.has(blockId) ||
          (!tracked && besideDeletions.tables.after.has(blockId))) &&
        !keepsTablesApart;
      const before = blockBefore;
      const after = blockAfter;
      // Tracked, only paragraphs that pending deletions already take follow
      // it: it ends its container as accepting leaves it, and retires the
      // break before it as a final paragraph's deletion does.
      const endsOnceAccepted =
        tracked &&
        operation.moveId === undefined &&
        followersGoOnAcceptance(doc, positionAfter(paragraph, doc));
      const lastBefore = lastPutBefore(previousId);
      const followsPutTable =
        !followed && lastBefore !== undefined && placesTable(lastBefore);
      const followsInsertedTable = keepsTablesApart || followsPutTable;
      // A paragraph the batch puts right after the table before it runs
      // first and stands before this one when the deletion runs.
      const tableBeforeGainsFollower =
        !followed &&
        before !== null &&
        before.type.name !== "paragraph" &&
        paragraphIdsIn(before).some((id) =>
          besideDeletions.paragraphsAfter.has(id),
        );
      const deleted = this.resolveBlockDeletion({
        operation,
        noteReferences,
        paragraph,
        projection: projection.value,
        projectionStory: story,
        doc,
        tracked,
        suggested,
        gainsFollower,
        keepsTablesApart,
        followsInsertedTable,
        keepsSectionMark,
        followsInsertedParagraph:
          lastBefore !== undefined && !placesTable(lastBefore),
        // The table stands right after it only when no paragraph the batch
        // inserts after it lands there too.
        precedesInsertedTable:
          besideDeletions.tables.after.has(blockId) &&
          !besideDeletions.paragraphsAfter.has(blockId),
        bordersRemovedTable:
          (before !== null && tableWillBeRemoved(before)) ||
          (after !== null && tableWillBeRemoved(after)),
        precedesRemovedTable: after !== null && tableWillBeRemoved(after),
        batchRemovesTable,
        // The paragraph before it is another when the deletion runs: the
        // batch puts one after it, or deletes it first.
        previousGainsFollower:
          (!followed || endsOnceAccepted) &&
          typeof previousId === "string" &&
          (besideDeletions.paragraphsAfter.has(previousId) ||
            besideDeletions.deleted.has(previousId) ||
            (keepsSectionMark && besideDeletions.insertedBeside.has(blockId))),
        blockBeforeJoin: blockBefore,
        tableBeforeGainsFollower,
        endsOnceAccepted,
        deletedRun:
          followed && !endsOnceAccepted
            ? { type: "none" }
            : deletedRunBefore({
                doc,
                paragraphStart: joinStart,
                besideDeletions,
                tracked,
                bounds: tracked || keepsSectionMark,
                ...(blockAfter === null &&
                !followed &&
                operation.moveId === undefined
                  ? {
                      tableGoesWithBatch: tableWillBeRemoved,
                      goneAfter: opening !== undefined,
                    }
                  : {}),
              }),
        refusal,
      });
      if (deleted.isErr()) return deleted;
      return Result.ok({
        ...deleted.value,
        ...(gainsFollower ? { besideDeletion: true as const } : {}),
        ...(followsPutTable ? { followsPutTable: true as const } : {}),
      });
    }
    let start = 0;
    let end = clean.text.length;
    let text = "";
    switch (operation.type) {
      case "replaceInBlock": {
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
        if (operation.quote !== undefined) {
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
        start = operation.range.startOffset;
        end = operation.range.endOffset;
        if (
          hashFolioAIBlockText(clean.text.slice(start, end)) !==
          operation.range.selectedTextHash
        )
          return refusal("staleRange");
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
    const from = projection.value.addressAt(range.from);
    const to = projection.value.addressAt(range.to);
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
          reservedBlockIds:
            liveReservedBlockIds ?? this.options.session.reservedBlockIds,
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
        const next = projection.value.nextParagraphInContainer(blockId);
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
      // takes the direct cuts: a comment the paragraph holds, or one the batch
      // adds, which stands before the edit runs.
      const addedComments = tracked
        ? batchCommentSpans(batchComments, blockId, clean.text)
        : [];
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
        commentedAt(gap - 1) ||
        commentedAt(gap) ||
        addedComments.some((span) => span.start <= gap && gap <= span.end);
      const touchesComment = (
        changes: readonly { start: number; end: number; text: string }[] | null,
      ) =>
        changes?.some((change) => {
          const changeStart = start + change.start;
          const changeEnd = start + change.end;
          for (let index = changeStart; index < changeEnd; index++)
            if (commentedAt(index)) return true;
          if (
            changeEnd > changeStart &&
            addedComments.some(
              (span) => span.start < changeEnd && changeStart < span.end,
            )
          )
            return true;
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
            projection.value
              .addressAt(
                changeFrom,
                changeFrom < changeTo ? "afterMarkers" : undefined,
              )
              .isOk() &&
            projection.value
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
            cleared && projection.value.addressAt(cleared.from, "afterMarkers");
          const clearedTo =
            cleared && projection.value.addressAt(cleared.to, "beforeMarkers");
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
              projection: projection.value,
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
          const sourceHolder = projection.value.doc.resolve(gap.from);
          if (
            sourceHolder.parent.type.name === "sdt" &&
            gap.to > sourceHolder.after()
          ) {
            const tailStart = sourceHolder.after();
            const tailFrom = projection.value.addressAt(
              tailStart,
              "afterMarkers",
            );
            const tailTo = projection.value.addressAt(gap.to, "beforeMarkers");
            if (tailFrom.isErr() || tailTo.isErr())
              return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
            intents.push({
              type: "replaceText",
              from: tailFrom.value,
              to: tailTo.value,
              text: "",
              inside: controlEdgesAt(projection.value.doc, tailStart, gap.to),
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
            ? projection.value.acceptedCaretAt(gap.from)
            : undefined;
        const changeFrom =
          caret ??
          (blockRetirement === undefined
            ? projection.value.addressAt(gap.from, edges?.start)
            : Result.ok(blockRetirement.from));
        const changeTo =
          caret ??
          (blockRetirement === undefined
            ? projection.value.addressAt(gap.to, edges?.end)
            : Result.ok(blockRetirement.to));
        if (changeFrom.isErr() || changeTo.isErr())
          return refusal("unsupportedBlock", undefined, INVALID_REQUEST);
        // A replacement of exactly a content control's text goes in the
        // control, as typing over it does, tracked or not. Text added at the
        // control's edge goes in it only when the operation's range is the
        // control's own: one that reaches past the control adds it beside.
        let inside = controlEdgesAt(projection.value.doc, gap.from, gap.to);
        if (
          gap.from === gap.to &&
          (inside.start === true || inside.end === true)
        ) {
          const edge = projection.value.doc.resolve(gap.from);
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
        const at = projection.value.addressAt(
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
        ? projection.value.paragraph(intent.nextBlockId)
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
