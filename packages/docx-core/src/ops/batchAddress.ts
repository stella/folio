/**
 * Batch address translator: moves snapshot-bound addresses across the effects
 * of operations applied earlier in listed order (batch contract section 3).
 *
 * All point and range movement delegates directly to the sequencing layer's
 * position algebra (`mapPositionOverOp`, `mapRangeOverOp` in
 * `sequencing/position.ts`). Paragraph identity, deletion holes, gap
 * ordering, and table structure live here alongside it so one owner answers
 * "where is this address now" with a typed result.
 */
import { panic } from "better-result";

import type { BlockContent, Document, Paragraph } from "../model/document";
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
  /** Immutable identity key (`idKey(snapshotId)` or `idKey(insertedId)`). */
  key: string;
  /** Current live `paraId` in the document (can change on `deletedFinalHoldsPrevious`). */
  id: string;
  /** Container key holding this paragraph. */
  containerKey: string;
};

type GoneParagraph =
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

const collectContainerParagraphs = (
  blocks: readonly BlockContent[],
  containerKey: string,
  out: Map<string, TrackedParagraph[]>,
  prefix: string,
): void => {
  const list: TrackedParagraph[] = [];
  out.set(containerKey, list);
  let tableIndex = 0;
  let wrapperIndex = 0;
  for (const block of blocks) {
    if (block.type === "paragraph") {
      if (block.paraId !== undefined) {
        list.push({
          key: idKey(block.paraId),
          id: block.paraId,
          containerKey,
        });
      }
      continue;
    }
    if (block.type === "table") {
      const tKey = `${prefix}t${String(tableIndex)}`;
      tableIndex += 1;
      for (const [r, row] of block.rows.entries()) {
        for (const [c, cell] of row.cells.entries()) {
          const cellKey = `${tKey}:r${String(r)}:c${String(c)}`;
          collectContainerParagraphs(cell.content, cellKey, out, `${cellKey}/`);
        }
      }
      continue;
    }
    if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      const wKey = `${prefix}w${String(wrapperIndex)}`;
      wrapperIndex += 1;
      collectContainerParagraphs(block.content, wKey, out, `${wKey}/`);
    }
  }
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

const insertedParagraphsOf = (blocks: readonly BlockContent[]): Paragraph[] => {
  const result: Paragraph[] = [];
  for (const block of blocks) {
    if (block.type === "paragraph") result.push(block);
  }
  return result;
};

/**
 * Translates snapshot-bound block, range, point, and gap addresses across
 * operations applied earlier in the same batch.
 */
export class BatchAddressTranslator {
  private readonly story: OpStory;
  private readonly containers: Map<string, TrackedParagraph[]>;
  private readonly byKey = new Map<string, TrackedParagraph>();
  private readonly byLiveId = new Map<string, TrackedParagraph>();
  private readonly gone = new Map<string, GoneParagraph>();
  private readonly putAfter = new Map<string, string[]>();
  private readonly opsLog: RecordedOp[] = [];
  private readonly opsByBlock = new Map<string, number[]>();

  private constructor(
    story: OpStory,
    containers: Map<string, TrackedParagraph[]>,
  ) {
    this.story = story;
    this.containers = containers;
    for (const list of containers.values()) {
      for (const paragraph of list) {
        this.byKey.set(paragraph.key, paragraph);
        this.byLiveId.set(idKey(paragraph.id), paragraph);
      }
    }
  }

  static fromDocument(
    document: Document,
    story: OpStory,
  ): BatchAddressTranslator {
    const containers = new Map<string, TrackedParagraph[]>();
    const body = storyBody(document, story);
    if (body !== undefined) {
      collectContainerParagraphs(body.content, "root", containers, "");
    }
    return new BatchAddressTranslator(story, containers);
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
          const target = this.byLiveId.get(idKey(blockId));
          if (target !== undefined) this.removeParagraph(target);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
        if (op.revision !== undefined) return;
        const first = this.byLiveId.get(idKey(op.blockId));
        const second = this.byLiveId.get(idKey(op.nextBlockId));
        if (first === undefined || second === undefined) return;
        const identity = meta.paragraphIdentity;
        if (
          identity?.type === "deletedFinalHoldsPrevious" &&
          idKey(identity.blockId) === idKey(op.nextBlockId) &&
          idKey(identity.retiredBlockId) === idKey(op.blockId)
        ) {
          // Final paragraph C is deleted; previous paragraph B takes live id C.
          recorded.deletedFinalKey = second.key;
          this.removeParagraph(second);
          this.byLiveId.delete(idKey(first.id));
          first.id = identity.blockId;
          this.byLiveId.set(idKey(first.id), first);
          return;
        }
        const survivor = op.survivor === SPLIT_HALVES.FIRST ? first : second;
        const retired = op.survivor === SPLIT_HALVES.FIRST ? second : first;
        this.joinParagraph(retired, survivor);
        return;
      }
      case DOCUMENT_OP_TYPES.SPLIT_BLOCK: {
        const split = this.byLiveId.get(idKey(op.at.blockId));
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
          key: idKey(op.newBlockId),
          id: op.newBlockId,
          containerKey: split.containerKey,
        };
        const insertAt = half === SPLIT_HALVES.FIRST ? at : at + 1;
        list.splice(insertAt, 0, created);
        this.byKey.set(created.key, created);
        this.byLiveId.set(idKey(created.id), created);
        if (half === SPLIT_HALVES.SECOND) {
          this.recordPutAfter(split.key, [created.key]);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_BLOCKS: {
        const inserted = insertedParagraphsOf(op.blocks);
        if (inserted.length === 0) return;
        if (op.at.type !== "before" && op.at.type !== "after") return;
        const anchor = this.byLiveId.get(idKey(op.at.blockId));
        if (anchor === undefined) return;
        const list = this.containers.get(anchor.containerKey);
        if (list === undefined) return;
        const at = list.indexOf(anchor);
        if (at < 0) return;
        const added: TrackedParagraph[] = [];
        for (const paragraph of inserted) {
          if (paragraph.paraId === undefined) continue;
          const entry: TrackedParagraph = {
            key: idKey(paragraph.paraId),
            id: paragraph.paraId,
            containerKey: anchor.containerKey,
          };
          added.push(entry);
          this.byKey.set(entry.key, entry);
          this.byLiveId.set(idKey(entry.id), entry);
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
      default:
        return;
    }
  }

  private removeParagraph(paragraph: TrackedParagraph): void {
    const list = this.containers.get(paragraph.containerKey);
    if (list === undefined) return;
    const at = list.indexOf(paragraph);
    if (at < 0) return;
    this.gone.set(paragraph.key, {
      type: "deleted",
      containerKey: paragraph.containerKey,
      before: list[at - 1]?.key,
      after: list[at + 1]?.key,
    });
    list.splice(at, 1);
    this.byKey.delete(paragraph.key);
    this.byLiveId.delete(idKey(paragraph.id));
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
    this.byKey.delete(retired.key);
    this.byLiveId.delete(idKey(retired.id));
  }

  private recordPutAfter(anchorKey: string, keys: readonly string[]): void {
    const existing = this.putAfter.get(anchorKey);
    if (existing === undefined) this.putAfter.set(anchorKey, [...keys]);
    else existing.push(...keys);
  }

  /** Translate a snapshot block id to its current live block id (contract 3.1). */
  translateBlock(snapshotBlockId: string): TranslationResult<LiveBlockAddress> {
    const standing = this.byKey.get(idKey(snapshotBlockId));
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
   * position (contract 3.2). Insertions at the same point stay before it so
   * point insertions land in listed order.
   */
  translatePoint(
    snapshotBlockId: string,
    offset: number,
    zeroWidthBefore?: number,
  ): TranslationResult<LivePointAddress> {
    const snapshotKey = idKey(snapshotBlockId);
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
      if (entry.deletedFinalKey === snapshotKey)
        return { status: "missingBlock" };
      const { op, effect } = entry;
      const pointBlockKey = idKey(point.blockId);
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS &&
        op.revision === undefined &&
        op.blockIds.some((id) => idKey(id) === pointBlockKey)
      )
        return { status: "missingBlock" };
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
        op.revision === undefined &&
        idKey(op.from.blockId) === idKey(point.blockId) &&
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
    let lastStanding: TrackedParagraph | undefined;
    for (const candidateKey of put) {
      const standing = this.byKey.get(candidateKey);
      if (standing !== undefined) lastStanding = standing;
    }
    const targetKey = lastStanding?.key ?? put.at(-1) ?? key;
    return this.gapAfter(targetKey);
  }

  private gapAfter(key: string): TranslationResult<LiveGapAddress> {
    const standing = this.byKey.get(key);
    if (standing !== undefined)
      return { status: "ok", address: { side: "after", blockId: standing.id } };
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.gapAfter(gone.into);
    if (gone.before !== undefined) return this.gapAfter(gone.before);
    const first = this.containers.get(gone.containerKey)?.at(0);
    return first === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address: { side: "before", blockId: first.id } };
  }

  private gapBefore(key: string): TranslationResult<LiveGapAddress> {
    const standing = this.byKey.get(key);
    if (standing !== undefined)
      return {
        status: "ok",
        address: { side: "before", blockId: standing.id },
      };
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "missingBlock" };
    if (gone.type === "joined") return this.gapBefore(gone.into);
    if (gone.after !== undefined) return this.gapBefore(gone.after);
    const last = this.containers.get(gone.containerKey)?.at(-1);
    return last === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address: { side: "after", blockId: last.id } };
  }
}
