/**
 * Batch address translator: moves snapshot-bound addresses across the effects
 * of operations applied earlier in listed order (batch contract section 3).
 *
 * All point and range movement delegates directly to the sequencing layer's
 * position algebra (`mapPositionOverOp`, `mapRangeOverOp` in
 * `sequencing/position.ts`). Paragraph identity, container block lists
 * (paragraphs, tables, wrappers), deletion holes, and gap ordering live here
 * so one owner answers "where is this address now" with a typed result.
 */
import { panic } from "better-result";

import type { BlockContent, Document, Table } from "../model/document";
import { storyBody } from "./blocks";
import { idKey } from "./ids";
import { isAnchoredComment } from "./sequencing/commentTransform";
import type { SequencedOpEffect } from "./sequencing/envelope";
import {
  mapPositionOverOp,
  mapRangeOverOp,
  type TextRange,
} from "./sequencing/position";
import { operationTargets } from "./sequencing/rebase";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type OpStory,
  SPLIT_HALVES,
  type TextPosition,
} from "./types";

/** Typed outcome of translating a snapshot-bound address to the live document. */
export type TranslationResult<T> =
  | { status: "ok"; address: T }
  | { status: "missingBlock" }
  | { status: "removedContent" };

export type LiveBlockAddress = { blockId: string };

export type LiveRangeAddress = {
  blockId: string;
  start: number;
  end: number;
};

export type LivePointAddress = {
  blockId: string;
  offset: number;
  zeroWidthBefore?: number;
};

export type LiveGapAddress = {
  side: "before" | "after";
  blockId: string;
  target: "paragraph" | "table";
};

export type BatchAppliedIdentity =
  | { type: "joined"; blockId: string; retiredBlockId: string }
  | {
      type: "deletedFinalHoldsPrevious";
      blockId: string;
      retiredBlockId: string;
    }
  | { type: "retained"; blockId: string };

export type BatchAppliedStep = {
  ops: readonly DocumentOp[];
  effects?: readonly (SequencedOpEffect | undefined)[];
  /**
   * Snapshot anchor id when the applied operation inserted blocks after it
   * (`insertAfterBlock`, `insertTable` after), so repeated insertions after
   * the same anchor stay in listed order (contract 3.3).
   */
  insertedAfterSnapshotId?: string;
  /** Paragraph identity reported by the applied operation, when any. */
  paragraphIdentity?: BatchAppliedIdentity;
};

type TrackedParagraph = {
  kind: "paragraph";
  /** Immutable identity key (`idKey(snapshotId)` or `idKey(insertedId)`). */
  key: string;
  /** Current live `paraId` in the document (can change on `deletedFinalHoldsPrevious`). */
  id: string;
  /** Container key holding this block. */
  containerKey: string;
};

type TrackedTable = {
  kind: "table";
  key: string;
  /** Keys of all cell containers inside this table. */
  cellContainerKeys: string[];
  containerKey: string;
};

type TrackedWrapper = {
  kind: "wrapper";
  key: string;
  childContainerKey: string;
  containerKey: string;
};

type TrackedBlock = TrackedParagraph | TrackedTable | TrackedWrapper;

type GoneBlock =
  | {
      type: "deleted";
      containerKey: string;
      before: string | undefined;
      after: string | undefined;
    }
  | { type: "joined"; into: string };

type RecordedOp = {
  op: DocumentOp;
  effect: SequencedOpEffect | undefined;
  /**
   * Snapshot key deleted by `deletedFinalHoldsPrevious` at this op, when this
   * op is the `JOIN_BLOCKS` that retired the previous paragraph's id onto it.
   */
  deletedFinalKey?: string;
};

const opBlockKeys = (
  op: DocumentOp,
  effect: SequencedOpEffect | undefined,
): string[] => {
  const keys = new Set<string>();
  const add = (id: string | undefined) => {
    if (id !== undefined) keys.add(idKey(id));
  };
  const targets = operationTargets(op);
  if (targets !== undefined) for (const id of targets) add(id);
  if (effect?.type === "touchedBlocks")
    for (const id of effect.blockIds) add(id);
  if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) add(op.newBlockId);
  if (isAnchoredComment(op)) {
    if (op.anchor.kind === "range") {
      add(op.anchor.from.blockId);
      add(op.anchor.to.blockId);
    } else {
      add(op.anchor.at.blockId);
    }
  }
  return [...keys];
};

const firstGreater = (indices: readonly number[], cursor: number): number => {
  let lo = 0;
  let hi = indices.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const value = indices[mid];
    if (value !== undefined && value <= cursor) lo = mid + 1;
    else hi = mid;
  }
  return indices[lo] ?? -1;
};

/**
 * Translates snapshot-bound block, range, point, and gap addresses across
 * operations applied earlier in the same batch.
 */
export class BatchAddressTranslator {
  private readonly story: OpStory;
  private readonly containers = new Map<string, TrackedBlock[]>();
  private readonly blockByKey = new Map<string, TrackedBlock>();
  private readonly paragraphByKey = new Map<string, TrackedParagraph>();
  private readonly paragraphByLiveId = new Map<string, TrackedParagraph>();
  private readonly tableByCellContainer = new Map<string, TrackedTable>();
  private readonly gone = new Map<string, GoneBlock>();
  private readonly putAfter = new Map<string, string[]>();
  private readonly opsLog: RecordedOp[] = [];
  private readonly opsByBlock = new Map<string, number[]>();
  private nextSyntheticKey = 0;

  private constructor(story: OpStory) {
    this.story = story;
  }

  static fromDocument(
    document: Document,
    story: OpStory,
  ): BatchAddressTranslator {
    const translator = new BatchAddressTranslator(story);
    const body = storyBody(document, story);
    if (body !== undefined) {
      translator.registerContainer("root", body.content);
    }
    return translator;
  }

  private freshSyntheticKey(prefix: string): string {
    const id = this.nextSyntheticKey;
    this.nextSyntheticKey += 1;
    return `${prefix}:${String(id)}`;
  }

  private registerContainer(
    containerKey: string,
    blocks: readonly BlockContent[],
  ): void {
    const list: TrackedBlock[] = [];
    this.containers.set(containerKey, list);
    for (const block of blocks) {
      const tracked = this.registerBlock(block, containerKey);
      if (tracked !== undefined) list.push(tracked);
    }
  }

  private registerBlock(
    block: BlockContent,
    containerKey: string,
  ): TrackedBlock | undefined {
    if (block.type === "paragraph") {
      if (block.paraId === undefined) return undefined;
      const entry: TrackedParagraph = {
        kind: "paragraph",
        key: idKey(block.paraId),
        id: block.paraId,
        containerKey,
      };
      this.blockByKey.set(entry.key, entry);
      this.paragraphByKey.set(entry.key, entry);
      this.paragraphByLiveId.set(idKey(entry.id), entry);
      return entry;
    }
    if (block.type === "table") return this.registerTable(block, containerKey);
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      const key = this.freshSyntheticKey("wrap");
      const childContainerKey = `${key}/content`;
      const entry: TrackedWrapper = {
        kind: "wrapper",
        key,
        childContainerKey,
        containerKey,
      };
      this.blockByKey.set(key, entry);
      this.registerContainer(childContainerKey, block.content);
      return entry;
    }
    return undefined;
  }

  private registerTable(table: Table, containerKey: string): TrackedTable {
    const key = this.freshSyntheticKey("tbl");
    const cellContainerKeys: string[] = [];
    const entry: TrackedTable = {
      kind: "table",
      key,
      cellContainerKeys,
      containerKey,
    };
    this.blockByKey.set(key, entry);
    for (const [r, row] of table.rows.entries()) {
      for (const [c, cell] of row.cells.entries()) {
        const cellKey = `${key}:r${String(r)}:c${String(c)}`;
        cellContainerKeys.push(cellKey);
        this.tableByCellContainer.set(cellKey, entry);
        this.registerContainer(cellKey, cell.content);
      }
    }
    return entry;
  }

  private firstStandingParagraphIn(
    containerKey: string,
  ): TrackedParagraph | undefined {
    const list = this.containers.get(containerKey);
    if (list === undefined) return undefined;
    for (const block of list) {
      const found = this.paragraphOfBlock(block);
      if (found !== undefined) return found;
    }
    return undefined;
  }

  private paragraphOfBlock(block: TrackedBlock): TrackedParagraph | undefined {
    if (block.kind === "paragraph") return block;
    if (block.kind === "table") {
      for (const cellKey of block.cellContainerKeys) {
        const found = this.firstStandingParagraphIn(cellKey);
        if (found !== undefined) return found;
      }
      return undefined;
    }
    return this.firstStandingParagraphIn(block.childContainerKey);
  }

  private gapAddressOf(
    block: TrackedBlock,
    side: "before" | "after",
  ): LiveGapAddress | undefined {
    if (block.kind === "paragraph")
      return { side, blockId: block.id, target: "paragraph" };
    if (block.kind === "table") {
      const representative = this.paragraphOfBlock(block);
      return representative === undefined
        ? undefined
        : { side, blockId: representative.id, target: "table" };
    }
    const representative = this.paragraphOfBlock(block);
    return representative === undefined
      ? undefined
      : { side, blockId: representative.id, target: "paragraph" };
  }

  /** Record the effects of one applied operation in listed order. */
  record(step: BatchAppliedStep): void {
    const { ops, effects, insertedAfterSnapshotId, paragraphIdentity } = step;
    for (const [index, op] of ops.entries()) {
      const effect = effects?.at(index);
      const stepIdx = this.opsLog.length;
      const recorded: RecordedOp = { op, effect };
      this.opsLog.push(recorded);
      for (const key of opBlockKeys(op, effect)) {
        const list = this.opsByBlock.get(key);
        if (list === undefined) this.opsByBlock.set(key, [stepIdx]);
        else list.push(stepIdx);
      }
      this.applyIdentityEffect(op, effect, recorded, {
        insertedAfterSnapshotId,
        paragraphIdentity,
      });
    }
  }

  private applyIdentityEffect(
    op: DocumentOp,
    effect: SequencedOpEffect | undefined,
    recorded: RecordedOp,
    meta: Pick<
      BatchAppliedStep,
      "insertedAfterSnapshotId" | "paragraphIdentity"
    >,
  ): void {
    switch (op.type) {
      case DOCUMENT_OP_TYPES.DELETE_BLOCKS: {
        if (op.revision !== undefined) return;
        for (const blockId of op.blockIds) {
          const target = this.paragraphByLiveId.get(idKey(blockId));
          if (target !== undefined) this.removeBlock(target);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.DELETE_TABLE: {
        if (op.revision !== undefined) return;
        const cellPara = this.paragraphByLiveId.get(idKey(op.blockId));
        if (cellPara === undefined) return;
        const table = this.tableByCellContainer.get(cellPara.containerKey);
        if (table === undefined) return;
        this.removeTable(table);
        return;
      }
      case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
        if (op.revision !== undefined) return;
        const first = this.paragraphByLiveId.get(idKey(op.blockId));
        const second = this.paragraphByLiveId.get(idKey(op.nextBlockId));
        if (first === undefined || second === undefined) return;
        const identity = meta.paragraphIdentity;
        if (
          identity?.type === "deletedFinalHoldsPrevious" &&
          idKey(identity.blockId) === idKey(op.nextBlockId) &&
          idKey(identity.retiredBlockId) === idKey(op.blockId)
        ) {
          // Final paragraph C is deleted; previous paragraph B takes live id C.
          recorded.deletedFinalKey = second.key;
          this.removeBlock(second);
          this.paragraphByLiveId.delete(idKey(first.id));
          first.id = identity.blockId;
          this.paragraphByLiveId.set(idKey(first.id), first);
          return;
        }
        const survivor = op.survivor === SPLIT_HALVES.FIRST ? first : second;
        const retired = op.survivor === SPLIT_HALVES.FIRST ? second : first;
        this.joinParagraph(retired, survivor);
        return;
      }
      case DOCUMENT_OP_TYPES.SPLIT_BLOCK: {
        const split = this.paragraphByLiveId.get(idKey(op.at.blockId));
        if (split === undefined) return;
        const list = this.containers.get(split.containerKey);
        if (list === undefined) return;
        const at = list.indexOf(split);
        if (at < 0) return;
        const half =
          op.newHalf ??
          (effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
            ? effect.newHalf
            : SPLIT_HALVES.SECOND);
        const created: TrackedParagraph = {
          kind: "paragraph",
          key: idKey(op.newBlockId),
          id: op.newBlockId,
          containerKey: split.containerKey,
        };
        const insertAt = half === SPLIT_HALVES.FIRST ? at : at + 1;
        list.splice(insertAt, 0, created);
        this.blockByKey.set(created.key, created);
        this.paragraphByKey.set(created.key, created);
        this.paragraphByLiveId.set(idKey(created.id), created);
        if (half === SPLIT_HALVES.SECOND) {
          this.recordPutAfter(split.key, [created.key]);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_BLOCKS: {
        if (op.at.type !== "before" && op.at.type !== "after") return;
        const anchor = this.paragraphByLiveId.get(idKey(op.at.blockId));
        if (anchor === undefined) return;
        const list = this.containers.get(anchor.containerKey);
        if (list === undefined) return;
        const at = list.indexOf(anchor);
        if (at < 0) return;
        const added: TrackedBlock[] = [];
        for (const block of op.blocks) {
          const tracked = this.registerBlock(block, anchor.containerKey);
          if (tracked !== undefined) added.push(tracked);
        }
        if (added.length === 0) return;
        const insertAt = op.at.type === "after" ? at + 1 : at;
        list.splice(insertAt, 0, ...added);
        if (meta.insertedAfterSnapshotId !== undefined) {
          this.recordPutAfter(
            idKey(meta.insertedAfterSnapshotId),
            added.map(({ key }) => key),
          );
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_TABLE: {
        if (op.at.type !== "before" && op.at.type !== "after") return;
        const anchor = this.paragraphByLiveId.get(idKey(op.at.blockId));
        if (anchor === undefined) return;
        const list = this.containers.get(anchor.containerKey);
        if (list === undefined) return;
        const at = list.indexOf(anchor);
        if (at < 0) return;
        const table = this.registerTable(op.table, anchor.containerKey);
        const insertAt = op.at.type === "after" ? at + 1 : at;
        list.splice(insertAt, 0, table);
        if (meta.insertedAfterSnapshotId !== undefined) {
          this.recordPutAfter(idKey(meta.insertedAfterSnapshotId), [table.key]);
        }
        return;
      }
      default:
        return;
    }
  }

  private removeBlock(block: TrackedBlock): void {
    const list = this.containers.get(block.containerKey);
    if (list === undefined) return;
    const at = list.indexOf(block);
    if (at < 0) return;
    this.gone.set(block.key, {
      type: "deleted",
      containerKey: block.containerKey,
      before: list[at - 1]?.key,
      after: list[at + 1]?.key,
    });
    list.splice(at, 1);
    this.blockByKey.delete(block.key);
    if (block.kind === "paragraph") {
      this.paragraphByKey.delete(block.key);
      this.paragraphByLiveId.delete(idKey(block.id));
    }
  }

  private removeTable(table: TrackedTable): void {
    this.removeBlock(table);
    for (const cellKey of table.cellContainerKeys) {
      const blocks = this.containers.get(cellKey);
      if (blocks !== undefined) {
        for (const child of [...blocks]) {
          if (child.kind === "table") this.removeTable(child);
          else this.removeBlock(child);
        }
      }
      this.containers.delete(cellKey);
      this.tableByCellContainer.delete(cellKey);
    }
  }

  private joinParagraph(
    retired: TrackedParagraph,
    survivor: TrackedParagraph,
  ): void {
    const list = this.containers.get(retired.containerKey);
    if (list !== undefined) {
      const at = list.indexOf(retired);
      if (at >= 0) list.splice(at, 1);
    }
    this.gone.set(retired.key, { type: "joined", into: survivor.key });
    this.blockByKey.delete(retired.key);
    this.paragraphByKey.delete(retired.key);
    this.paragraphByLiveId.delete(idKey(retired.id));
  }

  private recordPutAfter(anchorKey: string, keys: readonly string[]): void {
    const existing = this.putAfter.get(anchorKey);
    if (existing === undefined) this.putAfter.set(anchorKey, [...keys]);
    else existing.push(...keys);
  }

  /** Translate a snapshot block id to its current live block id (contract 3.1). */
  translateBlock(snapshotBlockId: string): TranslationResult<LiveBlockAddress> {
    const standing = this.paragraphByKey.get(idKey(snapshotBlockId));
    if (standing === undefined) return { status: "missingBlock" };
    return { status: "ok", address: { blockId: standing.id } };
  }

  /**
   * Translate a snapshot range `[start, end)` to its current live range
   * (contract 3.2). Non-empty ranges survive iff every character still stands,
   * contiguous, in one paragraph, with nothing inserted strictly inside; never
   * narrowed. Empty ranges translate as a point.
   */
  translateRange(
    snapshotBlockId: string,
    start: number,
    end: number,
  ): TranslationResult<LiveRangeAddress> {
    if (start === end) {
      const point = this.translatePoint(snapshotBlockId, start);
      if (point.status !== "ok") return point;
      return {
        status: "ok",
        address: {
          blockId: point.address.blockId,
          start: point.address.offset,
          end: point.address.offset,
        },
      };
    }
    const snapshotKey = idKey(snapshotBlockId);
    let current: TextRange = {
      story: this.story,
      blockId: snapshotBlockId,
      from: start,
      to: end,
    };
    let cursor = -1;
    for (;;) {
      const indices = this.opsByBlock.get(idKey(current.blockId));
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.opsLog[nextIdx] ?? panic("Missing recorded batch op", { nextIdx });
      if (entry.deletedFinalKey === snapshotKey)
        return { status: "removedContent" };
      const mapped = mapRangeOverOp(current, entry.op, entry.effect);
      if (mapped.status !== "ok") return mapped;
      current = mapped.range;
      cursor = nextIdx;
    }
    return {
      status: "ok",
      address: {
        blockId: current.blockId,
        start: current.from,
        end: current.to,
      },
    };
  }

  /**
   * Translate a snapshot point `(snapshotBlockId, offset)` to its current live
   * position (contract 3.2). Identity is checked first: a point into a directly
   * deleted paragraph always gives `missingBlock`, regardless of whether the
   * engine deleted it via `DELETE_BLOCKS` or `deletedFinalHoldsPrevious`.
   */
  translatePoint(
    snapshotBlockId: string,
    offset: number,
    zeroWidthBefore?: number,
  ): TranslationResult<LivePointAddress> {
    const snapshotKey = idKey(snapshotBlockId);
    const gone = this.gone.get(snapshotKey);
    if (gone?.type === "deleted") return { status: "missingBlock" };
    let point: TextPosition = {
      story: this.story,
      blockId: snapshotBlockId,
      offset,
      ...(zeroWidthBefore === undefined ? {} : { zeroWidthBefore }),
    };
    let cursor = -1;
    for (;;) {
      const indices = this.opsByBlock.get(idKey(point.blockId));
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.opsLog[nextIdx] ?? panic("Missing recorded batch op", { nextIdx });
      const { op, effect } = entry;
      const pointBlockKey = idKey(point.blockId);
      if (entry.deletedFinalKey === pointBlockKey)
        return { status: "missingBlock" };
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS &&
        op.revision === undefined &&
        op.blockIds.some((id) => idKey(id) === pointBlockKey)
      )
        return { status: "missingBlock" };
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
        op.revision === undefined &&
        idKey(op.from.blockId) === pointBlockKey &&
        op.from.offset < point.offset &&
        point.offset < op.to.offset
      )
        return { status: "removedContent" };
      const mapped = mapPositionOverOp(point, op, effect, "after");
      if (mapped === undefined) return { status: "removedContent" };
      point = mapped;
      cursor = nextIdx;
    }
    return {
      status: "ok",
      address: {
        blockId: point.blockId,
        offset: point.offset,
        ...(point.zeroWidthBefore === undefined
          ? {}
          : { zeroWidthBefore: point.zeroWidthBefore }),
      },
    };
  }

  /** Translate a snapshot block-insertion gap to its live anchor (contract 3.3). */
  translateGap(
    snapshotBlockId: string,
    side: "before" | "after",
  ): TranslationResult<LiveGapAddress> {
    const key = idKey(snapshotBlockId);
    if (side === "before") return this.gapBefore(key);
    const put = this.putAfter.get(key) ?? [];
    let lastStanding: TrackedBlock | undefined;
    for (const candidateKey of put) {
      const standing = this.blockByKey.get(candidateKey);
      if (standing !== undefined) lastStanding = standing;
    }
    const targetKey = lastStanding?.key ?? put.at(-1) ?? key;
    return this.gapAfter(targetKey);
  }

  private gapAfter(key: string): TranslationResult<LiveGapAddress> {
    const standing = this.blockByKey.get(key);
    if (standing !== undefined) {
      const address = this.gapAddressOf(standing, "after");
      return address === undefined
        ? { status: "missingBlock" }
        : { status: "ok", address };
    }
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.gapAfter(gone.into);
    if (gone.before !== undefined) return this.gapAfter(gone.before);
    const first = this.containers.get(gone.containerKey)?.at(0);
    if (first === undefined) return { status: "missingBlock" };
    const address = this.gapAddressOf(first, "before");
    return address === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address };
  }

  private gapBefore(key: string): TranslationResult<LiveGapAddress> {
    const standing = this.blockByKey.get(key);
    if (standing !== undefined) {
      const address = this.gapAddressOf(standing, "before");
      return address === undefined
        ? { status: "missingBlock" }
        : { status: "ok", address };
    }
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.gapBefore(gone.into);
    if (gone.after !== undefined) return this.gapBefore(gone.after);
    const last = this.containers.get(gone.containerKey)?.at(-1);
    if (last === undefined) return { status: "missingBlock" };
    const address = this.gapAddressOf(last, "after");
    return address === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address };
  }
}
