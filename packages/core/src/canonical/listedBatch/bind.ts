/**
 * Phase A of a listed-order batch: bind every operation once against the input
 * snapshot ("Binding" in `docs/document-operation-batches.md`).
 */
import type { Result } from "better-result";
import type { Node as PMNode } from "prosemirror-model";

import type { TableStructureBinding, TextPosition } from "@stll/docx-core/ops";

import {
  blockContentHash,
  editingBookmarksOf,
} from "../../ai-edits/blockContentHash";
import { describeCharacterSplit } from "../../ai-edits/character-boundaries";
import {
  buildCleanBlockText,
  resolveCleanTextRange,
} from "../../ai-edits/clean-text";
import {
  cutsIntoNoteReference,
  type NoteReferenceLabels,
} from "../../ai-edits/note-references";
import {
  collectNoteReferenceLabels,
  hashFolioAIBlockText,
} from "../../ai-edits/snapshot";
import { supportsTableInsertionMode } from "../../ai-edits/tableInsertionModes";
import type {
  FolioAIEditSkippedOperation,
  FolioAIEditSkipReason,
} from "../../ai-edits/types";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationBatch,
} from "../../document-operations";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../../types/canonicalCapabilities";
import type { CanonicalProjection } from "../canonicalSession";

const INVALID_REQUEST: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.invalidRequest,
};

export type ListedListStartPlace = { blockId: string; position: number };

export type BoundListedOperation = {
  operation: FolioDocumentOperation;
  snapshotBlockId: string;
  listStart?: ListedListStartPlace;
  logicalPoint?: TextPosition;
  logicalRange?: { from: TextPosition; to: TextPosition };
  boundCleanText?: string;
  boundCleanContainsNoteRef?: boolean;
  tableBinding?: TableStructureBinding;
  endTableBinding?: TableStructureBinding;
};

/** An operation on an empty content control, restated beside it. */
export type RestatedOperation = Result<
  {
    operation: FolioDocumentOperation;
    listStart?: ListedListStartPlace | undefined;
  },
  {
    reason: FolioAIEditSkipReason;
    detail?: string | undefined;
    ground?: CanonicalRefusalGround | undefined;
  }
>;

export type BindResult =
  | { status: "bound"; entry: BoundListedOperation }
  | {
      status: "skipped";
      skip: FolioAIEditSkippedOperation;
      refusal?: CanonicalRefusalGround;
    };

export const blockIdOfOperation = (
  operation: FolioDocumentOperation,
): string => {
  switch (operation.type) {
    case "replaceRange":
    case "formatRange":
    case "commentOnRange":
      return operation.range.blockId;
    case "replaceInBlock":
    case "replaceBlock":
    case "splitBlock":
    case "mergeBlockWithNext":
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
      return operation.blockId;
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};

export type BindListedOperationOptions = {
  operation: FolioDocumentOperation;
  batch: FolioDocumentOperationBatch;
  snapshotAnchors: Readonly<Record<string, { contentHash: string }>>;
  snapshotProjection: CanonicalProjection;
  bindTableStructure: (
    snapshotBlockId: string,
  ) => TableStructureBinding | undefined;
  snapshotBookmarks: ReturnType<typeof editingBookmarksOf>;
  getSnapshotNoteReferences: () => NoteReferenceLabels;
  suggestedSupportedTypes: ReadonlySet<FolioDocumentOperation["type"]>;
  checkUndefinedReference: (
    operation: FolioDocumentOperation,
  ) => { reason: FolioAIEditSkipReason; message?: string } | undefined;
  restateBesideEmptyControl: (
    operation: FolioDocumentOperation,
  ) => RestatedOperation;
  holdsParagraph: (doc: PMNode, blockId: string) => boolean;
};

const skipped = (
  id: string,
  reason: FolioAIEditSkipReason,
  message?: string,
  refusal?: CanonicalRefusalGround,
): BindResult => ({
  status: "skipped",
  skip: { id, reason, ...(message === undefined ? {} : { message }) },
  ...(refusal === undefined ? {} : { refusal }),
});

type BoundSpanResult =
  | {
      status: "range";
      range: { from: TextPosition; to: TextPosition };
      cleanText: string;
      containsNoteRef: boolean;
    }
  | { status: "point"; point: TextPosition }
  | BindResult;

const ANNOTATING_OPERATION_TYPES: ReadonlySet<FolioDocumentOperation["type"]> =
  new Set<FolioDocumentOperation["type"]>([
    "formatRange",
    "commentOnRange",
    "commentOnBlock",
  ]);

const bindCleanSpan = ({
  operationId,
  operationType,
  clean,
  start,
  end,
  snapshotProjection,
  allowPoint = false,
}: {
  operationId: string;
  operationType: FolioDocumentOperation["type"];
  clean: ReturnType<typeof buildCleanBlockText>;
  start: number;
  end: number;
  snapshotProjection: CanonicalProjection;
  allowPoint?: boolean;
}): BoundSpanResult => {
  const characterSplit = describeCharacterSplit(
    clean.text,
    [start, end],
    ANNOTATING_OPERATION_TYPES.has(operationType) ? "codePoint" : "grapheme",
  );
  if (characterSplit !== null) {
    return skipped(operationId, "splitsCharacter", characterSplit);
  }
  if (cutsIntoNoteReference(clean, start, end)) {
    return skipped(operationId, "protectedReference");
  }
  const range = resolveCleanTextRange({
    cleanBlock: clean,
    startOffset: start,
    endOffset: end,
  });
  if (!range) return skipped(operationId, "unsupportedBlock");
  const from = snapshotProjection.addressAt(range.from);
  const to = snapshotProjection.addressAt(range.to);
  if (from.isErr() || to.isErr()) {
    return skipped(operationId, "unsupportedBlock", undefined, INVALID_REQUEST);
  }
  if (allowPoint && end === start) {
    return { status: "point", point: from.value };
  }
  const containsNoteRef = clean.structuralBoundaries.some(
    (boundary) =>
      boundary.type === "noteReference" &&
      boundary.offset >= start &&
      boundary.offset + boundary.length <= end,
  );
  return {
    status: "range",
    range: { from: from.value, to: to.value },
    cleanText: clean.text.slice(start, end),
    containsNoteRef,
  };
};

const boundEntryFromSpan = ({
  operation,
  snapshotBlockId,
  listStart,
  span,
}: {
  operation: FolioDocumentOperation;
  snapshotBlockId: string;
  listStart: ListedListStartPlace | undefined;
  span: BoundSpanResult;
}): BindResult => {
  switch (span.status) {
    case "skipped":
    case "bound":
      return span;
    case "range":
      return {
        status: "bound",
        entry: {
          operation,
          snapshotBlockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalRange: span.range,
          boundCleanText: span.cleanText,
          boundCleanContainsNoteRef: span.containsNoteRef,
        },
      };
    case "point":
      return {
        status: "bound",
        entry: {
          operation,
          snapshotBlockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalPoint: span.point,
        },
      };
    default: {
      const unreachable: never = span;
      return unreachable;
    }
  }
};

/** Bind one operation once against the snapshot before any operation runs. */
export const bindListedOperation = ({
  operation,
  batch,
  snapshotAnchors,
  snapshotProjection,
  bindTableStructure,
  snapshotBookmarks,
  getSnapshotNoteReferences,
  suggestedSupportedTypes,
  checkUndefinedReference,
  restateBesideEmptyControl,
  holdsParagraph,
}: BindListedOperationOptions): BindResult => {
  if (
    batch.mode === "suggested" &&
    !suggestedSupportedTypes.has(operation.type)
  ) {
    return skipped(operation.id, "unsupportedMode");
  }
  const undefinedReference = checkUndefinedReference(operation);
  if (undefinedReference !== undefined) {
    return skipped(
      operation.id,
      undefinedReference.reason,
      undefinedReference.message,
    );
  }
  const restated = restateBesideEmptyControl(operation);
  if (restated.isErr()) {
    return skipped(
      operation.id,
      restated.error.reason,
      restated.error.detail,
      restated.error.ground,
    );
  }
  const effective = restated.value.operation;
  const listStart = restated.value.listStart;
  const blockId = blockIdOfOperation(effective);
  const anchor = Object.hasOwn(snapshotAnchors, blockId)
    ? snapshotAnchors[blockId]
    : undefined;
  if (anchor === undefined) return skipped(operation.id, "missingBlock");

  const snapshotDoc = snapshotProjection.doc;
  const paragraph = snapshotProjection.paragraph(blockId);
  if (paragraph === undefined) {
    return holdsParagraph(snapshotDoc, blockId)
      ? skipped(
          operation.id,
          "unsupportedBlock",
          "The session has no address in this paragraph.",
          INVALID_REQUEST,
        )
      : skipped(operation.id, "missingBlock");
  }
  if (
    (effective.type === "insertTable" ||
      effective.type === "insertSignatureTable") &&
    !supportsTableInsertionMode(effective.type, batch.mode ?? "tracked-changes")
  ) {
    return skipped(operation.id, "unsupportedMode");
  }
  const hash = blockContentHash(paragraph.node, snapshotBookmarks);
  if (
    effective.precondition &&
    hash !== effective.precondition.blockContentHash
  ) {
    return skipped(operation.id, "preconditionFailed");
  }
  if (hash !== anchor.contentHash) {
    return skipped(operation.id, "changedBlock");
  }

  switch (effective.type) {
    case "splitBlock": {
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const start = effective.offset;
      const end = start + (effective.separator?.length ?? 0);
      if (
        start <= 0 ||
        start >= clean.text.length ||
        clean.text.slice(start, end) !== (effective.separator ?? "")
      ) {
        return skipped(operation.id, "staleRange");
      }
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
          allowPoint: true,
        }),
      });
    }
    case "formatRange": {
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const start = effective.range.startOffset;
      const end = effective.range.endOffset;
      if (
        hashFolioAIBlockText(clean.text.slice(start, end)) !==
        effective.range.selectedTextHash
      ) {
        return skipped(operation.id, "staleRange");
      }
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
        }),
      });
    }
    case "insertBeforeBlock":
    case "insertAfterBlock":
    case "insertTable":
    case "insertSignatureTable": {
      // A block that goes beside a table names the table through its anchor.
      const besideTable =
        effective.type === "insertTable" ||
        effective.type === "insertSignatureTable" ||
        effective.tablePlacement === "besideTable";
      const tableBinding = besideTable
        ? bindTableStructure(blockId)
        : undefined;
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          ...(tableBinding === undefined ? {} : { tableBinding }),
        },
      };
    }
    case "deleteBlock":
    case "replaceBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties":
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
        },
      };
    case "replaceInBlock": {
      if (effective.find === "") return skipped(operation.id, "emptyOperation");
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const start = clean.text.indexOf(effective.find);
      if (start < 0) return skipped(operation.id, "missingFind");
      if (clean.text.indexOf(effective.find, start + 1) >= 0)
        return skipped(operation.id, "ambiguousFind");
      const end = start + effective.find.length;
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
        }),
      });
    }
    case "replaceRange":
    case "commentOnRange": {
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const start = effective.range.startOffset;
      const end = effective.range.endOffset;
      if (
        hashFolioAIBlockText(clean.text.slice(start, end)) !==
        effective.range.selectedTextHash
      ) {
        return skipped(operation.id, "staleRange");
      }
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
          allowPoint: true,
        }),
      });
    }
    case "commentOnBlock": {
      if (effective.quote === undefined) {
        return {
          status: "bound",
          entry: {
            operation: effective,
            snapshotBlockId: blockId,
            ...(listStart === undefined ? {} : { listStart }),
          },
        };
      }
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const start = clean.text.indexOf(effective.quote);
      if (start < 0) return skipped(operation.id, "missingFind");
      if (clean.text.indexOf(effective.quote, start + 1) >= 0)
        return skipped(operation.id, "ambiguousFind");
      const end = start + effective.quote.length;
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
        }),
      });
    }
    case "deleteNote": {
      const clean = buildCleanBlockText(paragraph.node, paragraph.start - 1, {
        fieldResults: "text",
        noteReferences: getSnapshotNoteReferences(),
      });
      const named = clean.structuralBoundaries.filter(
        (boundary) =>
          boundary.type === "noteReference" &&
          clean.text.slice(
            boundary.offset,
            boundary.offset + boundary.length,
          ) === effective.marker,
      );
      const reference = named.at(0);
      if (reference === undefined) return skipped(operation.id, "missingFind");
      if (named.length > 1) return skipped(operation.id, "ambiguousFind");
      const start = reference.offset;
      const end = start + effective.marker.length;
      return boundEntryFromSpan({
        operation: effective,
        snapshotBlockId: blockId,
        listStart,
        span: bindCleanSpan({
          operationId: operation.id,
          operationType: effective.type,
          clean,
          start,
          end,
          snapshotProjection,
        }),
      });
    }
    case "deleteTable":
    case "insertTableRow":
    case "deleteTableRow":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "splitTableCell": {
      const tableBinding = bindTableStructure(blockId);
      if (tableBinding === undefined) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          "The target block is not inside a table.",
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          tableBinding,
        },
      };
    }
    case "mergeTableCells": {
      const tableBinding = bindTableStructure(blockId);
      if (tableBinding === undefined) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          "The target block is not inside a table.",
          INVALID_REQUEST,
        );
      }
      if (effective.rowCount === undefined) {
        const endParagraph = snapshotProjection.paragraph(effective.endBlockId);
        if (endParagraph === undefined) {
          return skipped(operation.id, "missingBlock");
        }
        const endTableBinding = bindTableStructure(effective.endBlockId);
        if (
          endTableBinding === undefined ||
          endTableBinding.tableKey !== tableBinding.tableKey
        ) {
          return skipped(
            operation.id,
            "unsupportedBlock",
            "The merge's corners are not in one table.",
          );
        }
        return {
          status: "bound",
          entry: {
            operation: effective,
            snapshotBlockId: blockId,
            ...(listStart === undefined ? {} : { listStart }),
            tableBinding,
            endTableBinding,
          },
        };
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          tableBinding,
        },
      };
    }
    default: {
      const unreachable: never = effective;
      return unreachable;
    }
  }
};

export const createLazyNoteReferenceReader = (
  doc: PMNode,
): (() => NoteReferenceLabels) => {
  let cached: NoteReferenceLabels | undefined;
  return () => (cached ??= collectNoteReferenceLabels(doc));
};
