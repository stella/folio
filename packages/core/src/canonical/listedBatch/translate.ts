/**
 * Translate a snapshot-bound operation to its live document address using
 * `BatchAddressTranslator` ("Translation" in
 * `docs/document-operation-batches.md`).
 */
import { panic } from "better-result";

import { buildCleanBlockText } from "../../ai-edits/clean-text";
import type { NoteReferenceLabels } from "../../ai-edits/note-references";
import type { FolioAIEditSkipReason } from "../../ai-edits/types";
import type { FolioDocumentOperation } from "../../document-operations";
import {
  isCommentRangeBoundaryNode,
  readCommentRangeBoundaryMarker,
} from "../../prosemirror/commentRangeBoundaryAttrs";
import type { CanonicalProjection } from "../canonicalSession";
import type { BatchAddressTranslator } from "./address";
import type { BoundListedOperation } from "./bind";

export type ResolvedLiveCleanRange = {
  readonly startOffset: number;
  readonly endOffset: number;
};

export type TranslateResult =
  | {
      status: "ok";
      operation: FolioDocumentOperation;
      /**
       * Translated clean-text range in the batch's story, so block/range/note
       * operations never re-search the live text or route through a public
       * `textRange` handle limited to `"main"`.
       */
      resolvedRange?: ResolvedLiveCleanRange;
      /**
       * Translated logical grid column index for `deleteTableColumn` and
       * `insertTableColumn`, computed by `BatchAddressTranslator` (batch rule "Tables").
       */
      resolvedColumnIndex?: number;
      /** The insertion goes to the start of the list its anchor stands in. */
      atListStart?: true;
    }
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
  translator: BatchAddressTranslator;
  liveProjection: CanonicalProjection;
  getLiveNoteReferences: () => NoteReferenceLabels;
};

/** Whether a comment starts right before the outermost table round a block. */
const opensCommentBeforeTable = (
  projection: CanonicalProjection,
  blockId: string,
): boolean => {
  const held = projection.paragraph(blockId);
  if (held === undefined) return false;
  const $held = projection.doc.resolve(held.start);
  for (let depth = 1; depth <= $held.depth; depth += 1) {
    if ($held.node(depth).type.name !== "table") continue;
    const parent = $held.node(depth - 1);
    for (let index = $held.index(depth - 1) - 1; index >= 0; index -= 1) {
      const node = parent.child(index);
      if (!isCommentRangeBoundaryNode(node)) return false;
      const marker = readCommentRangeBoundaryMarker(node.attrs["marker"]);
      if (marker?.type === "commentRangeStart") return true;
    }
    return false;
  }
  return false;
};

type TranslatedCleanRange =
  | {
      status: "ok";
      blockId: string;
      startOffset: number;
      endOffset: number;
      liveText: string;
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
  if (
    entry.boundCleanText !== undefined &&
    entry.boundCleanText.length > 0 &&
    (startOffset >= endOffset ||
      (entry.boundCleanContainsNoteRef !== true &&
        liveText !== entry.boundCleanText))
  ) {
    return { status: "skipped", reason: "removedContent" };
  }
  return {
    status: "ok",
    blockId: liveBlockId,
    startOffset,
    endOffset,
    liveText,
  };
};

type SnapshotSpansOptions = Pick<
  TranslateBoundOperationOptions,
  "entry" | "translator" | "liveProjection"
> & {
  /** Positions in the document the operation met. */
  spans: readonly { from: number; to: number }[];
  snapshotProjection: CanonicalProjection;
};

/**
 * Where the snapshot's words that `spans` hold stood in the snapshot. Words
 * the batch itself put there stood nowhere.
 */
export const snapshotSpansOf = ({
  spans,
  entry: { snapshotBlockId, logicalRange },
  translator,
  liveProjection,
  snapshotProjection,
}: SnapshotSpansOptions): readonly { from: number; to: number }[] => {
  const source = snapshotProjection.paragraph(snapshotBlockId);
  const moved = translator.translateBlock(snapshotBlockId);
  if (source === undefined || moved.status !== "ok" || spans.length === 0)
    return [];
  const live = liveProjection.paragraph(moved.address.blockId);
  if (live === undefined) return [];
  if (translator.isUntouched(snapshotBlockId)) {
    const shift = source.start - live.start;
    return spans.map(({ from, to }) => ({
      from: from + shift,
      to: to + shift,
    }));
  }
  const liveOffsets = spans.map(({ from, to }) => ({
    from: live.gaps.offsetOf(from - live.start),
    to: live.gaps.offsetOf(to - live.start),
  }));
  const spanOf = (from: number, to: number) => {
    const first = source.gaps.at(from)?.at(0);
    const last = source.gaps.at(to)?.at(-1);
    return first === undefined || last === undefined
      ? []
      : [
          {
            from: source.start + first.position,
            to: source.start + last.position,
          },
        ];
  };
  if (logicalRange !== undefined) {
    // The words of a range stand together, so one shift moves them all.
    const range = translator.translateRange(
      snapshotBlockId,
      logicalRange.from.offset,
      logicalRange.to.offset,
    );
    if (range.status !== "ok") return [];
    const shift = logicalRange.from.offset - range.address.start;
    return liveOffsets.flatMap(({ from, to }) =>
      spanOf(from + shift, to + shift),
    );
  }
  // A replacement of a whole block the batch already changed: its words may
  // stand apart, so each is followed alone.
  const words: { from: number; to: number }[] = [];
  for (let offset = 0; offset < source.text.length; offset += 1) {
    const word = translator.translateRange(snapshotBlockId, offset, offset + 1);
    if (
      word.status !== "ok" ||
      word.address.blockId !== live.blockId ||
      !liveOffsets.some(
        ({ from, to }) => from <= word.address.start && word.address.end <= to,
      )
    )
      continue;
    const previous = words.at(-1);
    if (previous?.to === offset) previous.to = offset + 1;
    else words.push({ from: offset, to: offset + 1 });
  }
  return words.flatMap(({ from, to }) => spanOf(from, to));
};

/** Translate one snapshot-bound operation into a live single-call operation. */
export const translateBoundOperation = ({
  entry,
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
        entry.tableBinding?.outermostTableKey,
        (blockId) => opensCommentBeforeTable(liveProjection, blockId),
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        ...(moved.address.target === "listStart" ? { atListStart: true } : {}),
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
        entry.tableBinding?.outermostTableKey,
        (blockId) => opensCommentBeforeTable(liveProjection, blockId),
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      // An insertTable anchored in a cell always goes beside the outermost table (types.ts), so a table target needs no telling.
      return {
        status: "ok",
        ...(moved.address.target === "listStart" ? { atListStart: true } : {}),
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
    case "formatRange":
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
          },
        },
        resolvedRange: {
          startOffset: moved.startOffset,
          endOffset: moved.endOffset,
        },
      };
    }
    case "replaceInBlock": {
      // Pass the translated range directly so the live document is never
      // searched again and every story (main, header, footer, note) works.
      const moved = translateToLiveCleanRange({
        entry,
        translator,
        liveProjection,
        getLiveNoteReferences,
      });
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.blockId },
        resolvedRange: {
          startOffset: moved.startOffset,
          endOffset: moved.endOffset,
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
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.blockId },
        resolvedRange: {
          startOffset: moved.startOffset,
          endOffset: moved.endOffset,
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
        resolvedRange: {
          startOffset: moved.startOffset,
          endOffset: moved.endOffset,
        },
      };
    }
    case "deleteTable": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound deleteTable missing tableBinding");
      const moved = translator.translateTable(binding.tableKey);
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
      };
    }
    case "deleteTableRow": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound deleteTableRow missing tableBinding");
      const moved = translator.translateTableRow(
        binding.tableKey,
        binding.rowKey,
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
      };
    }
    case "insertTableRow": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound insertTableRow missing tableBinding");
      const side = operation.position ?? "after";
      const moved = translator.translateTableRowGap(
        binding.tableKey,
        binding.rowKey,
        side,
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.address.blockId,
          position: moved.address.side,
        },
      };
    }
    case "deleteTableColumn": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound deleteTableColumn missing tableBinding");
      const moved = translator.translateTableColumn(
        binding.tableKey,
        binding.colStartKey,
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
        resolvedColumnIndex: moved.address.columnIndex,
      };
    }
    case "insertTableColumn": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound insertTableColumn missing tableBinding");
      const side = operation.position ?? "after";
      const colKey =
        side === "before" ? binding.colStartKey : binding.colEndKey;
      const moved = translator.translateTableColumnGap(
        binding.tableKey,
        colKey,
        side,
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
        resolvedColumnIndex: moved.address.columnIndex,
      };
    }
    case "splitTableCell": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound splitTableCell missing tableBinding");
      const moved = translator.translateTableCell(
        binding.tableKey,
        binding.cellKey,
      );
      if (moved.status !== "ok")
        return { status: "skipped", reason: moved.status };
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.address.blockId },
      };
    }
    case "mergeTableCells": {
      const binding = entry.tableBinding;
      if (binding === undefined)
        return panic("Bound mergeTableCells missing tableBinding");
      const start = translator.translateTableCell(
        binding.tableKey,
        binding.cellKey,
      );
      if (start.status !== "ok")
        return { status: "skipped", reason: start.status };
      if (operation.rowCount === undefined) {
        const endBinding = entry.endTableBinding;
        if (endBinding === undefined)
          return panic("Bound mergeTableCells missing endTableBinding");
        const end = translator.translateTableCell(
          endBinding.tableKey,
          endBinding.cellKey,
        );
        if (end.status !== "ok")
          return { status: "skipped", reason: end.status };
        return {
          status: "ok",
          operation: {
            ...operation,
            blockId: start.address.blockId,
            endBlockId: end.address.blockId,
          },
        };
      }
      return {
        status: "ok",
        operation: { ...operation, blockId: start.address.blockId },
      };
    }
    default: {
      const unreachable: never = operation;
      return unreachable;
    }
  }
};
