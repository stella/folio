/**
 * Translate a snapshot-bound operation to its live document address using
 * `BatchAddressTranslator` (batch contract section 3).
 */
import { panic } from "better-result";

import type { BatchAddressTranslator } from "@stll/docx-core/ops";

import { buildCleanBlockText } from "../../ai-edits/clean-text";
import type { NoteReferenceLabels } from "../../ai-edits/note-references";
import { hashFolioAIBlockText } from "../../ai-edits/snapshot";
import type { FolioAIEditSkipReason } from "../../ai-edits/types";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationStory,
} from "../../document-operations";
import type { CanonicalProjection } from "../canonicalSession";
import type { BoundListedOperation } from "./bind";

export type TranslateResult =
  | { status: "ok"; operation: FolioDocumentOperation }
  | { status: "skipped"; reason: FolioAIEditSkipReason; message?: string };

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

export type TranslateBoundOperationOptions = {
  entry: BoundListedOperation;
  publicStory: FolioDocumentOperationStory;
  translator: BatchAddressTranslator;
  liveProjection: CanonicalProjection;
  getLiveNoteReferences: () => NoteReferenceLabels;
};

type TranslatedCleanRange =
  | {
      status: "ok";
      blockId: string;
      startOffset: number;
      endOffset: number;
      liveText: string;
      selectedTextHash: string;
    }
  | { status: "skipped"; reason: FolioAIEditSkipReason };

const translateToLiveCleanRange = ({
  entry,
  translator,
  liveProjection,
  getLiveNoteReferences,
}: Pick<
  TranslateBoundOperationOptions,
  "entry" | "translator" | "liveProjection" | "getLiveNoteReferences"
>): TranslatedCleanRange => {
  const { snapshotBlockId } = entry;
  let liveBlockId: string;
  let liveStartLogical: number;
  let liveEndLogical: number;
  if (entry.logicalRange !== undefined) {
    const moved = translator.translateRange(
      snapshotBlockId,
      entry.logicalRange.from.offset,
      entry.logicalRange.to.offset,
    );
    if (moved.status !== "ok")
      return { status: "skipped", reason: moved.status };
    liveBlockId = moved.address.blockId;
    liveStartLogical = moved.address.start;
    liveEndLogical = moved.address.end;
  } else if (entry.logicalPoint !== undefined) {
    const moved = translator.translatePoint(
      snapshotBlockId,
      entry.logicalPoint.offset,
      entry.logicalPoint.zeroWidthBefore,
    );
    if (moved.status !== "ok")
      return { status: "skipped", reason: moved.status };
    liveBlockId = moved.address.blockId;
    liveStartLogical = moved.address.offset;
    liveEndLogical = moved.address.offset;
  } else {
    return panic("Bound range operation lost its logical range or point");
  }
  const livePara = liveProjection.paragraph(liveBlockId);
  if (livePara === undefined)
    return { status: "skipped", reason: "removedContent" };
  const startGap = livePara.gaps.at(liveStartLogical)?.at(0);
  const endGap = livePara.gaps.at(liveEndLogical)?.at(0);
  if (startGap === undefined || endGap === undefined)
    return { status: "skipped", reason: "removedContent" };
  const liveClean = buildCleanBlockText(livePara.node, livePara.start - 1, {
    fieldResults: "text",
    noteReferences: getLiveNoteReferences(),
  });
  const startOffset = cleanOffsetOfDocPos(
    liveClean.offsets,
    livePara.start + startGap.position,
  );
  const endOffset = cleanOffsetOfDocPos(
    liveClean.offsets,
    livePara.start + endGap.position,
  );
  const liveText = liveClean.text.slice(startOffset, endOffset);
  return {
    status: "ok",
    blockId: liveBlockId,
    startOffset,
    endOffset,
    liveText,
    selectedTextHash: hashFolioAIBlockText(liveText),
  };
};

/** Translate one snapshot-bound operation into a live single-call operation. */
export const translateBoundOperation = ({
  entry,
  publicStory,
  translator,
  liveProjection,
  getLiveNoteReferences,
}: TranslateBoundOperationOptions): TranslateResult => {
  const { operation, snapshotBlockId } = entry;
  switch (operation.type) {
    case "replaceBlock":
    case "deleteBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties": {
      const moved = translator.translateBlock(snapshotBlockId);
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
      };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock": {
      const moved = translator.translateGap(
        snapshotBlockId,
        operation.type === "insertAfterBlock" ? "after" : "before",
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation:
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
              },
      };
    }
    case "insertTable":
    case "insertSignatureTable": {
      const moved = translator.translateGap(
        snapshotBlockId,
        operation.position === "before" ? "before" : "after",
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      // An insertTable anchored in a cell always goes beside the outermost table (types.ts), so moved.address.target is intentionally unused.
      return {
        status: "ok",
        operation: {
          ...operation,
          position: moved.address.side,
          blockId: moved.address.blockId,
        },
      };
    }
    case "splitBlock": {
      let moved:
        | ReturnType<BatchAddressTranslator["translateRange"]>
        | ReturnType<BatchAddressTranslator["translatePoint"]>;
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
        return panic("Bound splitBlock lost its logical offset");
      }
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      const liveBlockId = moved.address.blockId;
      const liveLogicalOffset =
        "start" in moved.address ? moved.address.start : moved.address.offset;
      const livePara = liveProjection.paragraph(liveBlockId);
      if (livePara === undefined)
        return { status: "skipped", reason: "missingBlock" };
      const gap = livePara.gaps.at(liveLogicalOffset)?.at(0);
      if (gap === undefined) return { status: "skipped", reason: "staleRange" };
      const liveClean = buildCleanBlockText(livePara.node, livePara.start - 1, {
        fieldResults: "text",
        noteReferences: getLiveNoteReferences(),
      });
      const liveOffset = cleanOffsetOfDocPos(
        liveClean.offsets,
        livePara.start + gap.position,
      );
      return {
        status: "ok",
        operation: { ...operation, blockId: liveBlockId, offset: liveOffset },
      };
    }
    case "formatRange": {
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          range: {
            ...operation.range,
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: moved.selectedTextHash,
          },
        },
      };
    }
    case "replaceRange":
    case "commentOnRange": {
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          range: {
            ...operation.range,
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: moved.selectedTextHash,
          },
        },
      };
    }
    case "replaceInBlock": {
      // Snapshot-bound find translates directly to a live `replaceRange` so
      // the live document is never searched again (contract section 2).
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      if (publicStory !== "main")
        return { status: "skipped", reason: "unsupportedBlock" };
      const { find: _find, blockId: _blockId, ...rest } = operation;
      return {
        status: "ok",
        operation: {
          ...rest,
          type: "replaceRange",
          range: {
            type: "textRange",
            story: publicStory,
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: moved.selectedTextHash,
          },
        },
      };
    }
    case "commentOnBlock": {
      if (operation.quote === undefined) {
        const moved = translator.translateBlock(snapshotBlockId);
        if (moved.status !== "ok")
          return { status: "skipped", reason: moved.status };
        return {
          status: "ok",
          operation: { ...operation, blockId: moved.address.blockId },
        };
      }
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      if (publicStory !== "main")
        return { status: "skipped", reason: "unsupportedBlock" };
      const { quote: _quote, blockId: _blockId, ...rest } = operation;
      return {
        status: "ok",
        operation: {
          ...rest,
          type: "commentOnRange",
          range: {
            type: "textRange",
            story: publicStory,
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: moved.selectedTextHash,
          },
        },
      };
    }
    case "deleteNote": {
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      if (moved.liveText.length === 0)
        return { status: "skipped", reason: "removedContent" };
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.blockId,
          marker: moved.liveText,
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
      return panic(
        "Operation type is not yet wired to listed-order translation",
        { type: operation.type },
      );
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};
