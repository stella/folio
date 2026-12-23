/**
 * Phase A of a listed-order batch: bind every operation once against the input
 * snapshot (batch contract section 2).
 */
import { panic, type Result } from "better-result";
import type { Node as PMNode } from "prosemirror-model";

import type { TextPosition } from "@stll/docx-core/ops";

import {
  blockContentHash,
  editingBookmarksOf,
} from "../../ai-edits/blockContentHash";
import {
  buildCleanBlockText,
  resolveCleanTextRange,
} from "../../ai-edits/clean-text";
import type { NoteReferenceLabels } from "../../ai-edits/note-references";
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
};

export type BindResult =
  | { status: "bound"; entry: BoundListedOperation }
  | {
      status: "skipped";
      skip: FolioAIEditSkippedOperation;
      refusal?: CanonicalRefusalGround;
    };

/**
 * Exhaustive classification of which operations run through the listed-order
 * fold in the current step. Untranslated operations are named explicitly so
 * adding a new operation type fails at compile time.
 */
export const isListedBatchOperationType = (
  operation: FolioDocumentOperation,
): boolean => {
  switch (operation.type) {
    // Step 3 + 4: paragraph, gap-anchored table, text, format, comment, note ops.
    case "insertBeforeBlock":
    case "insertAfterBlock":
    case "deleteBlock":
    case "replaceBlock":
    case "mergeBlockWithNext":
    case "splitBlock":
    case "setBlockParagraphProperties":
    case "insertTable":
    case "insertSignatureTable":
    case "formatRange":
    case "replaceInBlock":
    case "replaceRange":
    case "commentOnBlock":
    case "commentOnRange":
    case "deleteNote":
      return true;
    // Step 5 (table structure) — not migrated yet.
    case "deleteTable":
    case "insertTableRow":
    case "deleteTableRow":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "mergeTableCells":
    case "splitTableCell":
      return false;
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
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
  snapshotBookmarks: ReturnType<typeof editingBookmarksOf>;
  getSnapshotNoteReferences: () => NoteReferenceLabels;
  suggestedSupportedTypes: ReadonlySet<FolioDocumentOperation["type"]>;
  checkUndefinedReference: (
    operation: FolioDocumentOperation,
  ) => { reason: FolioAIEditSkipReason; message?: string } | undefined;
  restateBesideEmptyControl: (operation: FolioDocumentOperation) => Result<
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

/** Bind one operation once against the snapshot before any operation runs. */
export const bindListedOperation = ({
  operation,
  batch,
  snapshotAnchors,
  snapshotProjection,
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          ...(end > start
            ? { logicalRange: { from: from.value, to: to.value } }
            : { logicalPoint: from.value }),
        },
      };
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalRange: { from: from.value, to: to.value },
        },
      };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock":
    case "deleteBlock":
    case "replaceBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties":
    case "insertTable":
    case "insertSignatureTable":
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalRange: { from: from.value, to: to.value },
        },
      };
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          ...(end > start
            ? { logicalRange: { from: from.value, to: to.value } }
            : { logicalPoint: from.value }),
        },
      };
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalRange: { from: from.value, to: to.value },
        },
      };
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
      const range = resolveCleanTextRange({
        cleanBlock: clean,
        startOffset: start,
        endOffset: end,
      });
      if (!range) return skipped(operation.id, "unsupportedBlock");
      const from = snapshotProjection.addressAt(range.from);
      const to = snapshotProjection.addressAt(range.to);
      if (from.isErr() || to.isErr()) {
        return skipped(
          operation.id,
          "unsupportedBlock",
          undefined,
          INVALID_REQUEST,
        );
      }
      return {
        status: "bound",
        entry: {
          operation: effective,
          snapshotBlockId: blockId,
          ...(listStart === undefined ? {} : { listStart }),
          logicalRange: { from: from.value, to: to.value },
        },
      };
    }
    case "deleteTable":
    case "insertTableRow":
    case "deleteTableRow":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "mergeTableCells":
    case "splitTableCell":
      return panic("Operation type is not yet wired to listed-order binding", {
        type: effective.type,
      });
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
