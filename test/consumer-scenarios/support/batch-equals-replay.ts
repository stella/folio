/**
 * Contract-level batch-vs-single-call replay helper (`expectBatchEqualsReplay`).
 *
 * Applies `operations` as one batch on one reviewer and as restated single
 * calls in listed order on a second reviewer, then asserts they agree on:
 * - applied and skipped operation ids with exact skip reasons;
 * - per-operation `paragraphIdentity` receipts (with created ids matched by
 *   correspondence);
 * - live document blocks, section properties, comments, and range boundaries;
 * - accepted document (after accepting all suggestions and tracked changes);
 * - rejected document (after rejecting all suggestions and tracked changes).
 *
 * Uses only the public `FolioDocxReviewer` surface (`@stll/folio-core/server`).
 */
import { expect } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIBlock,
  type FolioAIEditSnapshot,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
  hashFolioAIBlockText,
} from "@stll/folio-core/server";

const idKey = (id: string): string => id.toUpperCase();

type ParagraphIdentity = NonNullable<
  FolioDocumentOperationResult["applied"][number]["paragraphIdentity"]
>;

type TrackedChar = {
  origin: { key: string; offset: number } | null;
  deleted: boolean;
};

type TrackedEntry =
  | {
      kind: "paragraph";
      key: string;
      id: string;
      container: string;
      chars: TrackedChar[];
    }
  | {
      kind: "table";
      key: string;
      container: string;
      cellKeys: string[];
    };

type GoneEntry =
  | {
      type: "deleted";
      container: string;
      before: string | undefined;
      after: string | undefined;
    }
  | { type: "joined"; into: string };

type BoundOp = {
  operation: FolioDocumentOperation;
  snapshotBlockId: string;
  boundRange?: { start: number; end: number; text: string };
  boundPoint?: number;
  preSkip?: string;
};

const blockIdOf = (operation: FolioDocumentOperation): string => {
  switch (operation.type) {
    case "replaceRange":
    case "formatRange":
    case "commentOnRange":
      return operation.range.blockId;
    default:
      return operation.blockId;
  }
};

const containerOf = (block: FolioAIBlock): string =>
  block.table === undefined
    ? "root"
    : `tbl:${String(block.table.tableIndex)}:r${String(block.table.rowIndex)}:c${String(block.table.cellIndex)}`;

const visibleTextOf = (chars: readonly TrackedChar[]): number =>
  chars.filter((c) => !c.deleted).length;

const writtenChars = (count: number): TrackedChar[] =>
  Array.from({ length: count }, () => ({ origin: null, deleted: false }));

const bindAgainstSnapshot = (
  operation: FolioDocumentOperation,
  snapshot: FolioAIEditSnapshot,
): BoundOp => {
  const snapshotBlockId = blockIdOf(operation);
  const block = snapshot.blocks.find(
    (b) => idKey(b.id) === idKey(snapshotBlockId),
  );
  if (block === undefined) return { operation, snapshotBlockId };
  if (
    operation.type === "replaceRange" ||
    operation.type === "formatRange" ||
    operation.type === "commentOnRange"
  ) {
    const { startOffset, endOffset } = operation.range;
    return {
      operation,
      snapshotBlockId,
      boundRange: {
        start: startOffset,
        end: endOffset,
        text: block.text.slice(startOffset, endOffset),
      },
    };
  }
  if (operation.type === "replaceInBlock") {
    if (operation.find.length === 0) {
      return { operation, snapshotBlockId, preSkip: "missingFind" };
    }
    const idx = block.text.indexOf(operation.find);
    if (idx < 0) {
      return { operation, snapshotBlockId, preSkip: "missingFind" };
    }
    const lastIdx = block.text.lastIndexOf(operation.find);
    if (idx !== lastIdx) {
      return { operation, snapshotBlockId, preSkip: "ambiguousFind" };
    }
    return {
      operation,
      snapshotBlockId,
      boundRange: {
        start: idx,
        end: idx + operation.find.length,
        text: operation.find,
      },
    };
  }
  if (operation.type === "commentOnBlock" && operation.quote !== undefined) {
    const idx = block.text.indexOf(operation.quote);
    if (idx < 0) {
      return { operation, snapshotBlockId, preSkip: "missingFind" };
    }
    const lastIdx = block.text.lastIndexOf(operation.quote);
    if (idx !== lastIdx) {
      return { operation, snapshotBlockId, preSkip: "ambiguousFind" };
    }
    return {
      operation,
      snapshotBlockId,
      boundRange: {
        start: idx,
        end: idx + operation.quote.length,
        text: operation.quote,
      },
    };
  }
  if (operation.type === "splitBlock") {
    if (operation.offset < 0 || operation.offset > block.text.length) {
      return { operation, snapshotBlockId, preSkip: "staleRange" };
    }
    if (operation.separator !== undefined && operation.separator.length > 0) {
      const end = operation.offset + operation.separator.length;
      if (block.text.slice(operation.offset, end) !== operation.separator) {
        return { operation, snapshotBlockId, preSkip: "staleRange" };
      }
      return {
        operation,
        snapshotBlockId,
        boundRange: {
          start: operation.offset,
          end,
          text: operation.separator,
        },
        boundPoint: operation.offset,
      };
    }
    return {
      operation,
      snapshotBlockId,
      boundPoint: operation.offset,
    };
  }
  return { operation, snapshotBlockId };
};

class PublicReplayModel {
  private readonly containers = new Map<string, TrackedEntry[]>();
  private readonly byKey = new Map<string, TrackedEntry>();
  private readonly paraByLiveId = new Map<
    string,
    Extract<TrackedEntry, { kind: "paragraph" }>
  >();
  private readonly gone = new Map<string, GoneEntry>();
  private readonly putAfter = new Map<string, string[]>();
  private readonly snapshotLengths = new Map<string, number>();
  private nextTableKey = 0;

  constructor(blocks: readonly FolioAIBlock[]) {
    this.initFromBlocks(blocks);
  }

  private initFromBlocks(blocks: readonly FolioAIBlock[]): void {
    const root: TrackedEntry[] = [];
    this.containers.set("root", root);
    const tablesByIndex = new Map<
      number,
      Extract<TrackedEntry, { kind: "table" }>
    >();
    let lastOuterCellContainer: string | undefined;
    for (const block of blocks) {
      if (block.kind === "diagnostic") continue;
      const key = idKey(block.id);
      this.snapshotLengths.set(key, block.text.length);
      const container = containerOf(block);
      const para: Extract<TrackedEntry, { kind: "paragraph" }> = {
        kind: "paragraph",
        key,
        id: block.id,
        container,
        chars: Array.from(block.text, (_, offset) => ({
          origin: { key, offset },
          deleted: false,
        })),
      };
      this.byKey.set(key, para);
      this.paraByLiveId.set(key, para);
      if (block.table === undefined) {
        lastOuterCellContainer = undefined;
        root.push(para);
      } else {
        const isNested =
          block.table.outerTableIndex !== undefined &&
          block.table.tableIndex !== block.table.outerTableIndex;
        let tbl = tablesByIndex.get(block.table.tableIndex);
        if (tbl === undefined) {
          const tKey = `tbl:${String(this.nextTableKey++)}`;
          const hostContainer =
            isNested && lastOuterCellContainer !== undefined
              ? lastOuterCellContainer
              : "root";
          tbl = {
            kind: "table",
            key: tKey,
            container: hostContainer,
            cellKeys: [],
          };
          tablesByIndex.set(block.table.tableIndex, tbl);
          this.byKey.set(tKey, tbl);
          const hostList = this.containers.get(hostContainer) ?? [];
          hostList.push(tbl);
          this.containers.set(hostContainer, hostList);
        }
        if (!isNested) {
          lastOuterCellContainer = container;
        }
        tbl.cellKeys.push(key);
        const cellList = this.containers.get(container) ?? [];
        cellList.push(para);
        this.containers.set(container, cellList);
      }
    }
  }

  liveIdOf(snapshotId: string): string | undefined {
    const entry = this.byKey.get(idKey(snapshotId));
    return entry?.kind === "paragraph" ? entry.id : undefined;
  }

  translateRange(
    snapshotId: string,
    start: number,
    end: number,
  ):
    | { status: "ok"; blockId: string; startOffset: number; endOffset: number }
    | { status: "skipped"; reason: "missingBlock" | "removedContent" } {
    if (start === end) {
      const pt = this.translatePoint(snapshotId, start);
      if (pt.status !== "ok") return pt;
      return {
        status: "ok",
        blockId: pt.blockId,
        startOffset: pt.offset,
        endOffset: pt.offset,
      };
    }
    const key = idKey(snapshotId);
    for (const para of this.paraByLiveId.values()) {
      let liveStart = -1;
      let liveEnd = -1;
      let matched = 0;
      let visIdx = 0;
      for (const ch of para.chars) {
        if (ch.deleted) continue;
        if (
          ch.origin !== null &&
          ch.origin.key === key &&
          ch.origin.offset >= start &&
          ch.origin.offset < end
        ) {
          if (liveStart < 0) liveStart = visIdx;
          if (ch.origin.offset !== start + matched) {
            return { status: "skipped", reason: "removedContent" };
          }
          matched += 1;
          liveEnd = visIdx + 1;
        } else if (liveStart >= 0 && matched < end - start) {
          // Something was inserted strictly inside the range.
          return { status: "skipped", reason: "removedContent" };
        }
        visIdx += 1;
      }
      if (matched === end - start) {
        return {
          status: "ok",
          blockId: para.id,
          startOffset: liveStart,
          endOffset: liveEnd,
        };
      }
      if (matched > 0) {
        return { status: "skipped", reason: "removedContent" };
      }
    }
    return { status: "skipped", reason: "removedContent" };
  }

  translatePoint(
    snapshotId: string,
    offset: number,
  ):
    | { status: "ok"; blockId: string; offset: number }
    | { status: "skipped"; reason: "missingBlock" | "removedContent" } {
    const key = idKey(snapshotId);
    const snapLen = this.snapshotLengths.get(key) ?? 0;
    const standing = this.byKey.get(key);
    if (snapLen === 0) {
      if (standing?.kind !== "paragraph")
        return { status: "skipped", reason: "missingBlock" };
      return { status: "ok", blockId: standing.id, offset: 0 };
    }
    const lookup = offset < snapLen ? offset : snapLen - 1;
    const past = offset < snapLen ? 0 : 1;
    for (const para of this.paraByLiveId.values()) {
      let visIdx = 0;
      for (const ch of para.chars) {
        if (ch.deleted) continue;
        if (
          ch.origin !== null &&
          ch.origin.key === key &&
          ch.origin.offset === lookup
        ) {
          return { status: "ok", blockId: para.id, offset: visIdx + past };
        }
        visIdx += 1;
      }
    }
    if (standing === undefined)
      return { status: "skipped", reason: "missingBlock" };
    return { status: "skipped", reason: "removedContent" };
  }

  translateGap(
    snapshotId: string,
    side: "before" | "after",
  ):
    | {
        status: "ok";
        side: "before" | "after";
        blockId: string;
        besideTable: boolean;
      }
    | { status: "skipped"; reason: "missingBlock" } {
    const key = idKey(snapshotId);
    if (side === "before") return this.gapBefore(key);
    const put = this.putAfter.get(key) ?? [];
    let lastStanding: TrackedEntry | undefined;
    for (const candidateKey of put) {
      const entry = this.byKey.get(candidateKey);
      if (entry !== undefined) lastStanding = entry;
    }
    const targetKey = lastStanding?.key ?? put.at(-1) ?? key;
    return this.gapAfter(targetKey);
  }

  private gapAddressOf(
    entry: TrackedEntry,
    side: "before" | "after",
  ):
    | {
        status: "ok";
        side: "before" | "after";
        blockId: string;
        besideTable: boolean;
      }
    | { status: "skipped"; reason: "missingBlock" } {
    if (entry.kind === "paragraph") {
      return { status: "ok", side, blockId: entry.id, besideTable: false };
    }
    const cellKey = entry.cellKeys.at(0);
    const cell = cellKey === undefined ? undefined : this.byKey.get(cellKey);
    if (cell?.kind !== "paragraph")
      return { status: "skipped", reason: "missingBlock" };
    return { status: "ok", side, blockId: cell.id, besideTable: true };
  }

  private gapAfter(key: string):
    | {
        status: "ok";
        side: "before" | "after";
        blockId: string;
        besideTable: boolean;
      }
    | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.byKey.get(key);
    if (standing !== undefined) return this.gapAddressOf(standing, "after");
    const gone = this.gone.get(key);
    if (gone === undefined)
      return { status: "skipped", reason: "missingBlock" };
    if (gone.type === "joined") return this.gapAfter(gone.into);
    if (gone.before !== undefined) {
      const beforeEntry = this.byKey.get(gone.before);
      if (
        beforeEntry?.kind === "table" &&
        beforeEntry.container !== "root" &&
        gone.after !== undefined
      ) {
        return this.gapBefore(gone.after);
      }
      return this.gapAfter(gone.before);
    }
    const first = this.containers.get(gone.container)?.at(0);
    if (first === undefined)
      return { status: "skipped", reason: "missingBlock" };
    return this.gapAddressOf(first, "before");
  }

  private gapBefore(key: string):
    | {
        status: "ok";
        side: "before" | "after";
        blockId: string;
        besideTable: boolean;
      }
    | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.byKey.get(key);
    if (standing !== undefined) return this.gapAddressOf(standing, "before");
    const gone = this.gone.get(key);
    if (gone === undefined)
      return { status: "skipped", reason: "missingBlock" };
    if (gone.type === "joined") return this.gapBefore(gone.into);
    if (gone.after !== undefined) {
      const afterEntry = this.byKey.get(gone.after);
      if (
        afterEntry?.kind === "table" &&
        afterEntry.container !== "root" &&
        gone.before !== undefined
      ) {
        return this.gapAfter(gone.before);
      }
      return this.gapBefore(gone.after);
    }
    const last = this.containers.get(gone.container)?.at(-1);
    if (last === undefined)
      return { status: "skipped", reason: "missingBlock" };
    return this.gapAddressOf(last, "after");
  }

  private removeEntry(entry: TrackedEntry): void {
    const list = this.containers.get(entry.container);
    if (list === undefined) return;
    const at = list.indexOf(entry);
    if (at < 0) return;
    this.gone.set(entry.key, {
      type: "deleted",
      container: entry.container,
      before: list[at - 1]?.key,
      after: list[at + 1]?.key,
    });
    list.splice(at, 1);
    this.byKey.delete(entry.key);
    if (entry.kind === "paragraph") {
      this.paraByLiveId.delete(idKey(entry.id));
    }
  }

  recordApplied(args: {
    bound: BoundOp;
    sent: FolioDocumentOperation;
    mode: FolioDocumentOperationMode;
    identity: ParagraphIdentity | undefined;
    afterBlocks: readonly FolioAIBlock[];
  }): void {
    const { bound, sent, mode, identity, afterBlocks } = args;
    const afterById = new Map(
      afterBlocks
        .filter((b) => b.kind !== "diagnostic")
        .map((b) => [idKey(b.id), b]),
    );
    const tracked = mode !== "direct";

    // 1. Handle deletedFinalHoldsPrevious (previous paragraph takes final's id
    // once retired in the live document).
    if (
      identity?.type === "deletedFinalHoldsPrevious" &&
      !afterById.has(idKey(identity.retiredBlockId))
    ) {
      const deletedFinal = this.paraByLiveId.get(idKey(identity.blockId));
      const prev = this.paraByLiveId.get(idKey(identity.retiredBlockId));
      if (deletedFinal !== undefined && prev !== undefined) {
        this.removeEntry(deletedFinal);
        this.paraByLiveId.delete(idKey(prev.id));
        prev.id = identity.blockId;
        this.paraByLiveId.set(idKey(prev.id), prev);
        return;
      }
    }

    // 2. Handle direct join / tracked same-author merge join (not deleteBlock
    // retraction, which leaves a deletion hole handled in step 5).
    if (identity?.type === "joined" && sent.type === "mergeBlockWithNext") {
      const retired = this.paraByLiveId.get(idKey(identity.retiredBlockId));
      const survivor = this.paraByLiveId.get(idKey(identity.blockId));
      if (retired !== undefined && survivor !== undefined) {
        const sep =
          sent.type === "mergeBlockWithNext" ? (sent.separator ?? "") : "";
        const merged = [
          ...retired.chars,
          ...writtenChars(sep.length),
          ...survivor.chars,
        ];
        const list = this.containers.get(retired.container);
        if (list !== undefined) {
          const at = list.indexOf(retired);
          if (at >= 0) list.splice(at, 1);
        }
        this.gone.set(retired.key, { type: "joined", into: survivor.key });
        this.byKey.delete(retired.key);
        this.paraByLiveId.delete(idKey(retired.id));
        survivor.chars = merged;
        const afterBlock = afterById.get(idKey(survivor.id));
        if (
          afterBlock !== undefined &&
          visibleTextOf(survivor.chars) !== afterBlock.text.length
        ) {
          survivor.chars = writtenChars(afterBlock.text.length);
        }
        return;
      }
    }

    // 3. Handle splitBlock: new paragraph inserted right after split target.
    if (sent.type === "splitBlock") {
      const split = this.paraByLiveId.get(idKey(sent.blockId));
      if (split !== undefined) {
        const list = this.containers.get(split.container);
        const at = list?.indexOf(split) ?? -1;
        const newBlock = afterBlocks.find(
          (b) => b.kind !== "diagnostic" && !this.paraByLiveId.has(idKey(b.id)),
        );
        if (list !== undefined && at >= 0 && newBlock !== undefined) {
          const splitAt = sent.offset;
          const sepLen = sent.separator?.length ?? 0;
          let vis = 0;
          let cut = split.chars.length;
          let cutEnd = split.chars.length;
          for (let i = 0; i < split.chars.length; i += 1) {
            if (!split.chars[i]!.deleted) {
              if (vis === splitAt) {
                cut = i;
                if (sepLen === 0) {
                  cutEnd = i;
                  break;
                }
              }
              if (sepLen > 0 && vis === splitAt + sepLen) {
                cutEnd = i;
                break;
              }
              vis += 1;
            }
          }
          if (sepLen === 0 && cut === split.chars.length) cutEnd = cut;
          const secondChars = split.chars.slice(cutEnd);
          split.chars = split.chars.slice(0, cut);
          const created: Extract<TrackedEntry, { kind: "paragraph" }> = {
            kind: "paragraph",
            key: idKey(newBlock.id),
            id: newBlock.id,
            container: split.container,
            chars: secondChars,
          };
          list.splice(at + 1, 0, created);
          this.byKey.set(created.key, created);
          this.paraByLiveId.set(created.key, created);
          const existing = this.putAfter.get(split.key);
          if (existing === undefined)
            this.putAfter.set(split.key, [created.key]);
          else existing.unshift(created.key);
        }
      }
      return;
    }

    // 4. Handle block/table insertions.
    if (
      sent.type === "insertBeforeBlock" ||
      sent.type === "insertAfterBlock" ||
      sent.type === "insertTable" ||
      sent.type === "insertSignatureTable"
    ) {
      const newBlocks = afterBlocks.filter(
        (b) => b.kind !== "diagnostic" && !this.paraByLiveId.has(idKey(b.id)),
      );
      if (newBlocks.length === 0) return;
      const anchorPara = this.paraByLiveId.get(idKey(sent.blockId));
      const isTableInsert =
        sent.type === "insertTable" || sent.type === "insertSignatureTable";
      const anchorContainer = isTableInsert
        ? "root"
        : (anchorPara?.container ?? "root");
      const list = this.containers.get(anchorContainer);
      const isAfter =
        sent.type === "insertAfterBlock" ||
        ((sent.type === "insertTable" ||
          sent.type === "insertSignatureTable") &&
          sent.position !== "before");
      const addedKeys: string[] = [];
      const tableBlocks = isTableInsert
        ? newBlocks.filter((b) => b.table !== undefined)
        : [];
      const plainBlocks = isTableInsert
        ? newBlocks.filter((b) => b.table === undefined)
        : newBlocks;
      const insertedEntries: TrackedEntry[] = [];
      if (tableBlocks.length > 0) {
        const tKey = `tbl:${String(this.nextTableKey++)}`;
        const cellKeys: string[] = [];
        for (const cb of tableBlocks) {
          const cKey = idKey(cb.id);
          const cContainer = containerOf(cb);
          const cPara: Extract<TrackedEntry, { kind: "paragraph" }> = {
            kind: "paragraph",
            key: cKey,
            id: cb.id,
            container: cContainer,
            chars: writtenChars(cb.text.length),
          };
          cellKeys.push(cKey);
          this.byKey.set(cKey, cPara);
          this.paraByLiveId.set(cKey, cPara);
          const cellList = this.containers.get(cContainer) ?? [];
          cellList.push(cPara);
          this.containers.set(cContainer, cellList);
        }
        const tbl: Extract<TrackedEntry, { kind: "table" }> = {
          kind: "table",
          key: tKey,
          container: anchorContainer,
          cellKeys,
        };
        this.byKey.set(tKey, tbl);
        insertedEntries.push(tbl);
        addedKeys.push(tKey);
      }
      const anchorAfterIdx =
        anchorPara === undefined
          ? -1
          : afterBlocks.findIndex((b) => idKey(b.id) === idKey(anchorPara.id));
      for (const pb of plainBlocks) {
        const pKey = idKey(pb.id);
        const pPara: Extract<TrackedEntry, { kind: "paragraph" }> = {
          kind: "paragraph",
          key: pKey,
          id: pb.id,
          container: anchorContainer,
          chars: writtenChars(pb.text.length),
        };
        this.byKey.set(pKey, pPara);
        this.paraByLiveId.set(pKey, pPara);
        insertedEntries.push(pPara);
        const pbAfterIdx = afterBlocks.findIndex((b) => idKey(b.id) === pKey);
        const isFinalRotationBeforeAnchor =
          sent.type === "insertAfterBlock" &&
          anchorAfterIdx >= 0 &&
          pbAfterIdx >= 0 &&
          pbAfterIdx < anchorAfterIdx;
        if (tableBlocks.length === 0 && !isFinalRotationBeforeAnchor) {
          addedKeys.push(pKey);
        }
      }
      if (list !== undefined && anchorPara !== undefined) {
        const idx = list.indexOf(anchorPara);
        if (idx < 0 && anchorPara.container !== "root") {
          // Anchor was a table cell; locate enclosing table in root.
          const rootList = this.containers.get("root");
          const tblIdx =
            rootList?.findIndex(
              (e) => e.kind === "table" && e.cellKeys.includes(anchorPara.key),
            ) ?? -1;
          if (rootList !== undefined && tblIdx >= 0) {
            rootList.splice(
              isAfter ? tblIdx + 1 : tblIdx,
              0,
              ...insertedEntries,
            );
          }
        } else if (idx >= 0) {
          list.splice(isAfter ? idx + 1 : idx, 0, ...insertedEntries);
        }
      }
      if (
        bound.operation.type === "insertAfterBlock" ||
        ((bound.operation.type === "insertTable" ||
          bound.operation.type === "insertSignatureTable") &&
          bound.operation.position !== "before")
      ) {
        const snapKey = idKey(bound.snapshotBlockId);
        const existing = this.putAfter.get(snapKey);
        if (existing === undefined) this.putAfter.set(snapKey, [...addedKeys]);
        else existing.push(...addedKeys);
      }
      return;
    }

    // 5. Handle deletions (direct removal or tracked same-author retraction).
    for (const para of [...this.paraByLiveId.values()]) {
      if (!afterById.has(idKey(para.id))) {
        this.removeEntry(para);
      }
    }

    // 6. Sync character arrays for modified surviving paragraphs.
    if (sent.type === "deleteBlock" && tracked) {
      const target = this.paraByLiveId.get(idKey(sent.blockId));
      if (target !== undefined) {
        for (const ch of target.chars) ch.deleted = true;
      }
      return;
    }
    if (sent.type === "deleteBlock" && !tracked) {
      const target = this.paraByLiveId.get(idKey(sent.blockId));
      if (target !== undefined) target.chars = [];
      return;
    }
    if (sent.type === "replaceBlock") {
      const target = this.paraByLiveId.get(idKey(sent.blockId));
      const afterBlock = afterById.get(idKey(sent.blockId));
      if (target !== undefined && afterBlock !== undefined) {
        target.chars = writtenChars(afterBlock.text.length);
      }
      return;
    }
    if (sent.type === "replaceRange") {
      const target = this.paraByLiveId.get(idKey(sent.range.blockId));
      if (target !== undefined) {
        const { startOffset, endOffset } = sent.range;
        let vis = 0;
        let startIdx = target.chars.length;
        let endIdx = target.chars.length;
        for (let i = 0; i < target.chars.length; i += 1) {
          if (!target.chars[i]!.deleted) {
            if (vis === startOffset) startIdx = i;
            vis += 1;
            if (vis === endOffset) {
              endIdx = i + 1;
              break;
            }
          }
        }
        if (startOffset === endOffset) endIdx = startIdx;
        if (tracked) {
          for (let i = startIdx; i < endIdx; i += 1)
            target.chars[i]!.deleted = true;
          target.chars.splice(endIdx, 0, ...writtenChars(sent.replace.length));
        } else {
          target.chars.splice(
            startIdx,
            endIdx - startIdx,
            ...writtenChars(sent.replace.length),
          );
        }
      }
      return;
    }
    if (sent.type === "replaceInBlock" && bound.boundRange !== undefined) {
      const target = this.paraByLiveId.get(idKey(sent.blockId));
      const afterBlock = afterById.get(idKey(sent.blockId));
      if (target !== undefined && afterBlock !== undefined) {
        const tr = this.translateRange(
          bound.snapshotBlockId,
          bound.boundRange.start,
          bound.boundRange.end,
        );
        if (tr.status === "ok") {
          const { startOffset, endOffset } = tr;
          let vis = 0;
          let startIdx = target.chars.length;
          let endIdx = target.chars.length;
          for (let i = 0; i < target.chars.length; i += 1) {
            if (!target.chars[i]!.deleted) {
              if (vis === startOffset) startIdx = i;
              vis += 1;
              if (vis === endOffset) {
                endIdx = i + 1;
                break;
              }
            }
          }
          if (tracked) {
            for (let i = startIdx; i < endIdx; i += 1)
              target.chars[i]!.deleted = true;
            target.chars.splice(
              endIdx,
              0,
              ...writtenChars(sent.replace.length),
            );
          } else {
            target.chars.splice(
              startIdx,
              endIdx - startIdx,
              ...writtenChars(sent.replace.length),
            );
          }
        }
      }
    }
  }
}

export type ExpectBatchEqualsReplayOptions = {
  bytes: ArrayBuffer | Uint8Array;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  author?: string;
  atomic?: boolean;
};

const toBuffer = (bytes: ArrayBuffer | Uint8Array): ArrayBuffer =>
  bytes instanceof ArrayBuffer
    ? bytes.slice(0)
    : bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);

const snapshotOf = (
  reviewer: FolioDocxReviewer,
  story?: FolioEditableDocumentStoryHandle,
): FolioAIEditSnapshot => {
  if (story === undefined || story.type === "main") {
    return reviewer.snapshot();
  }
  const snap = reviewer.snapshotStory(story);
  if (snap === undefined) {
    throw new Error(`Missing story snapshot: ${JSON.stringify(story)}`);
  }
  return snap;
};

const applyTo = (
  reviewer: FolioDocxReviewer,
  options: {
    mode: FolioDocumentOperationMode;
    operations: readonly FolioDocumentOperation[];
    atomic?: boolean;
    story?: FolioEditableDocumentStoryHandle;
    revisionStamp?: { date: string; idSeed: number };
  },
): FolioDocumentOperationResult => {
  const snapshot = snapshotOf(reviewer, options.story);
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: options.mode,
    ...(options.atomic === undefined ? {} : { atomic: options.atomic }),
    operations: [...options.operations],
  };
  const stamp =
    options.revisionStamp === undefined
      ? {}
      : { revisionStamp: options.revisionStamp };
  return options.story === undefined
    ? reviewer.applyDocumentOperations(batch, {
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      })
    : reviewer.applyDocumentOperationsToStory({
        story: options.story,
        batch,
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      });
};

const normalizeBlockIds = (
  blocks: readonly FolioAIBlock[],
  originalIds: ReadonlySet<string>,
) => {
  const created = new Map<string, string>();
  const mapId = (id: string) => {
    const key = idKey(id);
    if (originalIds.has(key)) return key;
    let alias = created.get(key);
    if (alias === undefined) {
      alias = `new-${String(created.size)}`;
      created.set(key, alias);
    }
    return alias;
  };
  const listIds = new Map<number, number>();
  const mapNumbering = (
    numbering: FolioAIBlock["statedNumbering"],
  ): unknown => {
    if (numbering === undefined) return null;
    if (numbering.kind === "reference") {
      let alias = listIds.get(numbering.numId);
      if (alias === undefined) {
        alias = listIds.size;
        listIds.set(numbering.numId, alias);
      }
      return { ...numbering, numId: alias };
    }
    return numbering;
  };
  return blocks
    .filter((b) => b.kind !== "diagnostic")
    .map((b) => ({
      id: mapId(b.id),
      kind: b.kind,
      text: b.text,
      styleId: b.styleId ?? null,
      alignment: b.directAlignment ?? null,
      numbering: mapNumbering(b.statedNumbering),
      table:
        b.table === undefined
          ? null
          : {
              tableIndex: b.table.tableIndex,
              rowIndex: b.table.rowIndex,
              gridColumnIndex: b.table.gridColumnIndex,
            },
    }));
};

const sectionWidthsOf = (reviewer: FolioDocxReviewer) =>
  reviewer
    .toDocument()
    .package.document.content.filter(
      (b) => b.type !== "bookmarkStart" && b.type !== "bookmarkEnd",
    )
    .map((b) =>
      b.type === "paragraph"
        ? (b.sectionProperties?.pageWidth ?? null)
        : b.type,
    );

const bookmarkCountOf = (reviewer: FolioDocxReviewer) => {
  const raw = JSON.stringify(reviewer.toDocument().package.document.content);
  return (raw.match(/bookmark(Start|End)/gu) ?? []).length;
};

const normalizedCommentsOf = (
  reviewer: FolioDocxReviewer,
  originalIds: ReadonlySet<string>,
) =>
  reviewer.getComments().map(({ author, text, anchoredText, blockId }) => ({
    author,
    text,
    anchoredText,
    blockId: originalIds.has(idKey(blockId)) ? idKey(blockId) : "new",
  }));

const acceptEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.acceptSuggestion(suggestionId);
  }
  reviewer.acceptAll();
};

const rejectEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.rejectSuggestion(suggestionId);
  }
  reviewer.rejectAll();
};

const restateForSingleCall = (
  bound: BoundOp,
  model: PublicReplayModel,
  liveSnapshot: FolioAIEditSnapshot,
  mode: FolioDocumentOperationMode,
  _story?: FolioEditableDocumentStoryHandle,
):
  | { status: "ok"; operation: FolioDocumentOperation }
  | { status: "skipped"; reason: string } => {
  if (bound.preSkip !== undefined) {
    return { status: "skipped", reason: bound.preSkip };
  }
  const { operation, snapshotBlockId } = bound;
  switch (operation.type) {
    case "replaceBlock":
    case "deleteBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties": {
      const liveId = model.liveIdOf(snapshotBlockId);
      if (liveId === undefined)
        return { status: "skipped", reason: "missingBlock" };
      return { status: "ok", operation: { ...operation, blockId: liveId } };
    }
    case "commentOnBlock": {
      if (operation.quote === undefined || bound.boundRange === undefined) {
        const liveId = model.liveIdOf(snapshotBlockId);
        if (liveId === undefined)
          return { status: "skipped", reason: "missingBlock" };
        return { status: "ok", operation: { ...operation, blockId: liveId } };
      }
      const moved = model.translateRange(
        snapshotBlockId,
        bound.boundRange.start,
        bound.boundRange.end,
      );
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.blockId),
      );
      if (liveBlock === undefined)
        return { status: "skipped", reason: "removedContent" };
      return {
        status: "ok",
        operation: {
          id: operation.id,
          type: "commentOnRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
          comment: operation.comment,
        },
      };
    }
    case "replaceInBlock": {
      if (bound.boundRange === undefined) {
        const liveId = model.liveIdOf(snapshotBlockId);
        if (liveId === undefined)
          return { status: "skipped", reason: "missingBlock" };
        return { status: "ok", operation: { ...operation, blockId: liveId } };
      }
      const moved = model.translateRange(
        snapshotBlockId,
        bound.boundRange.start,
        bound.boundRange.end,
      );
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.blockId),
      );
      if (liveBlock === undefined)
        return { status: "skipped", reason: "removedContent" };
      return {
        status: "ok",
        operation: {
          id: operation.id,
          type: "replaceRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
          replace: operation.replace,
          ...(operation.comment === undefined
            ? {}
            : { comment: operation.comment }),
        },
      };
    }
    case "replaceRange":
    case "formatRange":
    case "commentOnRange": {
      const { start, end } = bound.boundRange ?? {
        start: operation.range.startOffset,
        end: operation.range.endOffset,
      };
      const moved = model.translateRange(snapshotBlockId, start, end);
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.blockId),
      );
      if (liveBlock === undefined)
        return { status: "skipped", reason: "removedContent" };
      return {
        status: "ok",
        operation: {
          ...operation,
          range: {
            ...operation.range,
            blockId: moved.blockId,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
        },
      };
    }
    case "splitBlock": {
      if (bound.boundRange !== undefined) {
        const moved = model.translateRange(
          snapshotBlockId,
          bound.boundRange.start,
          bound.boundRange.end,
        );
        if (moved.status !== "ok") {
          if (mode !== "direct" && moved.reason === "removedContent") {
            const liveId = model.liveIdOf(snapshotBlockId);
            if (liveId !== undefined) {
              return {
                status: "ok",
                operation: { ...operation, blockId: liveId },
              };
            }
          }
          return moved;
        }
        return {
          status: "ok",
          operation: {
            ...operation,
            blockId: moved.blockId,
            offset: moved.startOffset,
          },
        };
      }
      const moved = model.translatePoint(
        snapshotBlockId,
        bound.boundPoint ?? operation.offset,
      );
      if (moved.status !== "ok") {
        if (mode !== "direct" && moved.reason === "removedContent") {
          const liveId = model.liveIdOf(snapshotBlockId);
          if (liveId !== undefined) {
            return {
              status: "ok",
              operation: { ...operation, blockId: liveId },
            };
          }
        }
        return moved;
      }
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.blockId,
          offset: moved.offset,
        },
      };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock": {
      const side = operation.type === "insertAfterBlock" ? "after" : "before";
      const moved = model.translateGap(snapshotBlockId, side);
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation:
          moved.side === "after"
            ? {
                ...operation,
                type: "insertAfterBlock",
                blockId: moved.blockId,
                ...(moved.besideTable
                  ? { tablePlacement: "besideTable" as const }
                  : {}),
              }
            : {
                ...operation,
                type: "insertBeforeBlock",
                blockId: moved.blockId,
                ...(moved.besideTable
                  ? { tablePlacement: "besideTable" as const }
                  : {}),
              },
      };
    }
    case "insertTable":
    case "insertSignatureTable": {
      const side = operation.position === "before" ? "before" : "after";
      const moved = model.translateGap(snapshotBlockId, side);
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          position: moved.side,
          blockId: moved.blockId,
        },
      };
    }
    default:
      return { status: "ok", operation };
  }
};

export type ReplayOperationsInTurnOptions = {
  reviewer: FolioDocxReviewer;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  atomic?: boolean;
  stampForIndex?: (index: number) => { date: string; idSeed: number };
};

/**
 * Replay `operations` on `reviewer` one at a time in listed order, restating
 * each operation's address against the live state per the batch contract.
 */
export const replayOperationsInTurn = ({
  reviewer,
  operations,
  mode,
  story,
  atomic,
  stampForIndex,
}: ReplayOperationsInTurnOptions) => {
  const initialSnapshot = snapshotOf(reviewer, story);
  const boundOps = operations.map((op) =>
    bindAgainstSnapshot(op, initialSnapshot),
  );
  const model = new PublicReplayModel(initialSnapshot.blocks);
  const applied: { id: string; paragraphIdentity?: ParagraphIdentity }[] = [];
  const skipped: { id: string; reason: string }[] = [];
  const answers: string[] = [];

  const isAtomic = atomic === true;
  for (const [index, bound] of boundOps.entries()) {
    const liveSnap = snapshotOf(reviewer, story);
    const restated = restateForSingleCall(bound, model, liveSnap, mode, story);
    if (restated.status === "skipped") {
      skipped.push({ id: bound.operation.id, reason: restated.reason });
      answers.push(restated.reason);
      if (isAtomic) break;
      continue;
    }
    const step = applyTo(reviewer, {
      mode,
      operations: [restated.operation],
      story,
      ...(stampForIndex === undefined
        ? {}
        : { revisionStamp: stampForIndex(index) }),
    });
    const stepApplied = step.applied.at(0);
    const stepSkipped = step.skipped.at(0);
    if (stepApplied !== undefined) {
      model.recordApplied({
        bound,
        sent: restated.operation,
        mode,
        identity: stepApplied.paragraphIdentity,
        afterBlocks: snapshotOf(reviewer, story).blocks,
      });
      applied.push({
        id: bound.operation.id,
        ...(stepApplied.paragraphIdentity === undefined
          ? {}
          : { paragraphIdentity: stepApplied.paragraphIdentity }),
      });
      answers.push("applied");
    } else if (stepSkipped !== undefined) {
      skipped.push({ id: bound.operation.id, reason: stepSkipped.reason });
      answers.push(stepSkipped.reason);
      if (isAtomic) break;
    }
  }
  return { applied, skipped, answers };
};

/**
 * Run `operations` as a batch and as restated single calls in listed order,
 * asserting full contract agreement across live, accepted, and rejected views.
 */
export const expectBatchEqualsReplay = async ({
  bytes,
  operations,
  mode,
  story,
  author = "Reviewer",
  atomic,
}: ExpectBatchEqualsReplayOptions) => {
  const openReviewer = () =>
    FolioDocxReviewer.fromBuffer(toBuffer(bytes), {
      author,
      session: "canonical",
    });

  const batchReviewer = await openReviewer();
  const replayReviewer = await openReviewer();

  const initialSnapshot = snapshotOf(batchReviewer, story);
  const originalIds = new Set(initialSnapshot.blocks.map((b) => idKey(b.id)));
  const boundOps = operations.map((op) =>
    bindAgainstSnapshot(op, initialSnapshot),
  );

  const fixedDate = "2026-01-02T03:04:05Z";
  // 1. Run as a single batch.
  const batchResult = applyTo(batchReviewer, {
    mode,
    operations,
    atomic,
    story,
    revisionStamp: { date: fixedDate, idSeed: 100_000 },
  });

  // 2. Run as restated single calls in listed order.
  const model = new PublicReplayModel(initialSnapshot.blocks);
  const replayApplied: { id: string; paragraphIdentity?: ParagraphIdentity }[] =
    [];
  const replaySkipped: { id: string; reason: string }[] = [];

  const isAtomic = atomic === true;
  for (const [index, bound] of boundOps.entries()) {
    const liveSnap = snapshotOf(replayReviewer, story);
    const restated = restateForSingleCall(bound, model, liveSnap, mode, story);
    if (restated.status === "skipped") {
      replaySkipped.push({ id: bound.operation.id, reason: restated.reason });
      if (isAtomic) break;
      continue;
    }
    const step = applyTo(replayReviewer, {
      mode,
      operations: [restated.operation],
      story,
      revisionStamp: { date: fixedDate, idSeed: 100_000 + 100 * (index + 1) },
    });
    const applied = step.applied.at(0);
    const skipped = step.skipped.at(0);
    if (applied !== undefined) {
      model.recordApplied({
        bound,
        sent: restated.operation,
        mode,
        identity: applied.paragraphIdentity,
        afterBlocks: snapshotOf(replayReviewer, story).blocks,
      });
      replayApplied.push({
        id: bound.operation.id,
        ...(applied.paragraphIdentity === undefined
          ? {}
          : { paragraphIdentity: applied.paragraphIdentity }),
      });
    } else if (skipped !== undefined) {
      replaySkipped.push({ id: bound.operation.id, reason: skipped.reason });
      if (isAtomic) break;
    }
  }

  // Compare applied & skipped ids + exact skip reasons.
  if (isAtomic && replaySkipped.length > 0) {
    expect(batchResult.applied).toEqual([]);
    expect(batchResult.skipped.length).toBeGreaterThan(0);
    return { batchReviewer, replayReviewer, batchResult };
  }
  if (!isAtomic || replaySkipped.length === 0) {
    expect(batchResult.applied.map((a) => a.id)).toEqual(
      replayApplied.map((a) => a.id),
    );
    expect(
      batchResult.skipped.map(({ id, reason }) => ({ id, reason })),
    ).toEqual(replaySkipped);
    // Compare paragraphIdentity receipt kinds (normalizing created ids).
    const normIdentity = (id: ParagraphIdentity | undefined) => {
      if (id === undefined) return undefined;
      if (id.type === "retained")
        return {
          type: id.type,
          blockId: originalIds.has(idKey(id.blockId))
            ? idKey(id.blockId)
            : "new",
        };
      return {
        type: id.type,
        blockId: originalIds.has(idKey(id.blockId)) ? idKey(id.blockId) : "new",
        retiredBlockId: originalIds.has(idKey(id.retiredBlockId))
          ? idKey(id.retiredBlockId)
          : "new",
      };
    };
    expect(
      batchResult.applied.map((a) => ({
        id: a.id,
        identity: normIdentity(a.paragraphIdentity),
      })),
    ).toEqual(
      replayApplied.map((a) => ({
        id: a.id,
        identity: normIdentity(a.paragraphIdentity),
      })),
    );
  }

  // Compare live document blocks, section widths, bookmarks, and comments.
  expect(
    normalizeBlockIds(snapshotOf(batchReviewer, story).blocks, originalIds),
  ).toEqual(
    normalizeBlockIds(snapshotOf(replayReviewer, story).blocks, originalIds),
  );
  if (story === undefined || story.type === "main") {
    expect(sectionWidthsOf(batchReviewer)).toEqual(
      sectionWidthsOf(replayReviewer),
    );
    expect(bookmarkCountOf(batchReviewer)).toEqual(
      bookmarkCountOf(replayReviewer),
    );
  }
  expect(normalizedCommentsOf(batchReviewer, originalIds)).toEqual(
    normalizedCommentsOf(replayReviewer, originalIds),
  );

  // Compare accepted & rejected states (for tracked-changes and suggested).
  if (mode !== "direct") {
    const batchAccepted = await FolioDocxReviewer.fromBuffer(
      await batchReviewer.toBuffer(),
      { author, session: "canonical" },
    );
    const replayAccepted = await FolioDocxReviewer.fromBuffer(
      await replayReviewer.toBuffer(),
      { author, session: "canonical" },
    );
    if (mode === "suggested") {
      // Suggestions are not saved to disk until accepted; accept on forks.
      const bAcc = batchReviewer.fork();
      const rAcc = replayReviewer.fork();
      acceptEverything(bAcc);
      acceptEverything(rAcc);
      expect(
        normalizeBlockIds(snapshotOf(bAcc, story).blocks, originalIds),
      ).toEqual(normalizeBlockIds(snapshotOf(rAcc, story).blocks, originalIds));
      if (story === undefined || story.type === "main") {
        expect(sectionWidthsOf(bAcc)).toEqual(sectionWidthsOf(rAcc));
        expect(bookmarkCountOf(bAcc)).toEqual(bookmarkCountOf(rAcc));
      }
      const bRej = batchReviewer.fork();
      const rRej = replayReviewer.fork();
      rejectEverything(bRej);
      rejectEverything(rRej);
      expect(
        normalizeBlockIds(snapshotOf(bRej, story).blocks, originalIds),
      ).toEqual(normalizeBlockIds(snapshotOf(rRej, story).blocks, originalIds));
    } else {
      acceptEverything(batchAccepted);
      acceptEverything(replayAccepted);
      expect(
        normalizeBlockIds(snapshotOf(batchAccepted, story).blocks, originalIds),
      ).toEqual(
        normalizeBlockIds(
          snapshotOf(replayAccepted, story).blocks,
          originalIds,
        ),
      );
      if (story === undefined || story.type === "main") {
        expect(sectionWidthsOf(batchAccepted)).toEqual(
          sectionWidthsOf(replayAccepted),
        );
        expect(bookmarkCountOf(batchAccepted)).toEqual(
          bookmarkCountOf(replayAccepted),
        );
      }
      const batchRejected = await FolioDocxReviewer.fromBuffer(
        await batchReviewer.toBuffer(),
        { author, session: "canonical" },
      );
      const replayRejected = await FolioDocxReviewer.fromBuffer(
        await replayReviewer.toBuffer(),
        { author, session: "canonical" },
      );
      rejectEverything(batchRejected);
      rejectEverything(replayRejected);
      expect(
        normalizeBlockIds(snapshotOf(batchRejected, story).blocks, originalIds),
      ).toEqual(
        normalizeBlockIds(
          snapshotOf(replayRejected, story).blocks,
          originalIds,
        ),
      );
    }
  }

  return { batchReviewer, replayReviewer, batchResult };
};
