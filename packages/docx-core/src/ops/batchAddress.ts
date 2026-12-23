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
import { contentWidth, paragraphLength } from "./offsets";
import { isAnchoredComment } from "./sequencing/commentTransform";
import type { SequencedOpEffect } from "./sequencing/envelope";
import { isInlineInsertion } from "./sequencing/points";
import {
  mapPositionOverOp,
  mapRangeOverOp,
  type TextRange,
} from "./sequencing/position";
import { operationTargets } from "./sequencing/rebase";
import {
  findStoryBody,
  packageStoryOf,
  sameStory,
  textBoxStoriesIn,
} from "./stories";
import { locateParagraphThroughTextBoxes } from "./textBoxRouting";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type OpStory,
  SPLIT_HALVES,
  type TableInsertionPoint,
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
  /** Pre-step document used to measure split/join effects when `effects` is omitted. */
  before?: Document;
  /** Post-step document fallback when `hasLiveParagraph` is not provided. */
  after?: Document;
  /** O(1) live-paragraph membership check (avoids walking the story on tracked deletions/resolves). */
  hasLiveParagraph?: (id: string) => boolean;
  /** Live paragraph ids targeted by the step that a tracked retraction may remove. */
  candidateRemovedIds?: readonly string[];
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
  /** Current live `paraId` in the document (can change on end-of-list deletion). */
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
  /** Live block id keys deleted outright by this op (direct deletion or final-deletion). */
  deletedLiveIds?: ReadonlySet<string>;
  /** Live block id key emptied in place (lone/table-preceded final DELETE_BLOCKS). */
  emptiedLiveId?: string;
  /** When end-of-list DELETE_BLOCKS moves `fromKey`'s words onto `toId`. */
  renamedLiveBlock?: { fromKey: string; toId: string };
};

const opTargetStory = (op: DocumentOp): OpStory | undefined => {
  if ("story" in op && op.story !== undefined) return op.story;
  if (
    "at" in op &&
    typeof op.at === "object" &&
    op.at !== null &&
    "story" in op.at
  )
    return op.at.story;
  if (
    "from" in op &&
    typeof op.from === "object" &&
    op.from !== null &&
    "story" in op.from
  )
    return op.from.story;
  return undefined;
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
  if (op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS)
    for (const id of op.blockIds) add(id);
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

const measureStepEffects = (
  before: Document,
  story: OpStory,
  ops: readonly DocumentOp[],
): (SequencedOpEffect | undefined)[] => {
  const lengthDelta = new Map<string, number>();
  const currentLength = (blockId: string): number | undefined => {
    const located = locateParagraphThroughTextBoxes(before, story, blockId);
    const para = located?.blocks[located.index];
    if (para?.type !== "paragraph") return undefined;
    return paragraphLength(para) + (lengthDelta.get(idKey(blockId)) ?? 0);
  };
  return ops.map((op): SequencedOpEffect | undefined => {
    if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT) {
      const key = idKey(op.at.blockId);
      lengthDelta.set(key, (lengthDelta.get(key) ?? 0) + op.text.length);
      return undefined;
    }
    if (op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT && isInlineInsertion(op)) {
      const key = idKey(op.at.blockId);
      lengthDelta.set(
        key,
        (lengthDelta.get(key) ?? 0) + contentWidth(op.slice.content),
      );
      return undefined;
    }
    if (
      op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
      op.revision === undefined
    ) {
      const key = idKey(op.from.blockId);
      lengthDelta.set(
        key,
        (lengthDelta.get(key) ?? 0) - (op.to.offset - op.from.offset),
      );
      return undefined;
    }
    if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) {
      const len = currentLength(op.at.blockId);
      return {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        newHalf:
          op.newHalf ??
          (len !== undefined && op.at.offset === len
            ? SPLIT_HALVES.SECOND
            : SPLIT_HALVES.FIRST),
      };
    }
    if (
      op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
      op.revision === undefined
    ) {
      const len = currentLength(op.blockId);
      return len === undefined
        ? undefined
        : { type: DOCUMENT_OP_TYPES.JOIN_BLOCKS, firstLength: len };
    }
    return undefined;
  });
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
    options?: { isAddressableParagraph?: (id: string) => boolean },
  ): BatchAddressTranslator {
    const translator = new BatchAddressTranslator(story);
    const filter = options?.isAddressableParagraph;
    const body = storyBody(document, story);
    if (body !== undefined) {
      translator.registerContainer("root", body.content, filter);
    }
    for (const [index, box] of textBoxStoriesIn(document, story).entries()) {
      const boxBody = findStoryBody(document, box);
      if (boxBody !== undefined) {
        translator.registerContainer(
          `textBox:${String(index)}`,
          boxBody.content,
          filter,
        );
      }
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
    isAddressableParagraph?: (id: string) => boolean,
  ): void {
    const list: TrackedBlock[] = [];
    this.containers.set(containerKey, list);
    for (const block of blocks) {
      const tracked = this.registerBlock(
        block,
        containerKey,
        isAddressableParagraph,
      );
      if (tracked !== undefined) list.push(tracked);
    }
  }

  private registerBlock(
    block: BlockContent,
    containerKey: string,
    isAddressableParagraph?: (id: string) => boolean,
  ): TrackedBlock | undefined {
    if (block.type === "paragraph") {
      if (block.paraId === undefined) return undefined;
      if (
        isAddressableParagraph !== undefined &&
        !isAddressableParagraph(block.paraId)
      ) {
        return undefined;
      }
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

  private boundaryParagraphIn(
    containerKey: string,
    edge: "first" | "last",
  ): TrackedParagraph | undefined {
    const list = this.containers.get(containerKey);
    if (list === undefined) return undefined;
    if (edge === "first") {
      for (const block of list) {
        const found = this.paragraphOfBlock(block, "first");
        if (found !== undefined) return found;
      }
      return undefined;
    }
    for (let i = list.length - 1; i >= 0; i -= 1) {
      const block = list[i];
      if (block === undefined) continue;
      const found = this.paragraphOfBlock(block, "last");
      if (found !== undefined) return found;
    }
    return undefined;
  }

  private paragraphOfBlock(
    block: TrackedBlock,
    edge: "first" | "last",
  ): TrackedParagraph | undefined {
    if (block.kind === "paragraph") return block;
    if (block.kind === "table") {
      const keys =
        edge === "first"
          ? block.cellContainerKeys
          : [...block.cellContainerKeys].reverse();
      for (const cellKey of keys) {
        const found = this.boundaryParagraphIn(cellKey, edge);
        if (found !== undefined) return found;
      }
      return undefined;
    }
    return this.boundaryParagraphIn(block.childContainerKey, edge);
  }

  private gapAddressOf(
    block: TrackedBlock,
    side: "before" | "after",
  ): LiveGapAddress | undefined {
    if (block.kind === "paragraph")
      return { side, blockId: block.id, target: "paragraph" };
    if (block.kind === "table") {
      const representative = this.paragraphOfBlock(block, "first");
      return representative === undefined
        ? undefined
        : { side, blockId: representative.id, target: "table" };
    }
    // For a block wrapper (e.g. content control), `before` anchors at its first
    // paragraph and `after` at its last paragraph so an insertion after the
    // wrapper lands past all of its paragraphs rather than inside after the first.
    const representative = this.paragraphOfBlock(
      block,
      side === "before" ? "first" : "last",
    );
    return representative === undefined
      ? undefined
      : { side, blockId: representative.id, target: "paragraph" };
  }

  private resolveInsertionSlot(at: TableInsertionPoint):
    | {
        list: TrackedBlock[];
        containerKey: string;
        insertAt: number;
      }
    | undefined {
    const anchor = this.paragraphByLiveId.get(idKey(at.blockId));
    if (anchor === undefined) return undefined;
    switch (at.type) {
      case "before":
      case "after": {
        const list = this.containers.get(anchor.containerKey);
        if (list === undefined) return undefined;
        const idx = list.indexOf(anchor);
        if (idx < 0) return undefined;
        return {
          list,
          containerKey: anchor.containerKey,
          insertAt: at.type === "after" ? idx + 1 : idx,
        };
      }
      case "beforeTable":
      case "afterTable": {
        const table = this.tableByCellContainer.get(anchor.containerKey);
        if (table === undefined) return undefined;
        const list = this.containers.get(table.containerKey);
        if (list === undefined) return undefined;
        const idx = list.indexOf(table);
        if (idx < 0) return undefined;
        return {
          list,
          containerKey: table.containerKey,
          insertAt: at.type === "afterTable" ? idx + 1 : idx,
        };
      }
      case "containerStart": {
        const list = this.containers.get(anchor.containerKey);
        if (list === undefined) return undefined;
        return {
          list,
          containerKey: anchor.containerKey,
          insertAt: 0,
        };
      }
      default: {
        const exhaustive: never = at;
        return exhaustive;
      }
    }
  }

  private indexStepForBlock(blockKey: string, stepIdx: number): void {
    const list = this.opsByBlock.get(blockKey);
    if (list === undefined) this.opsByBlock.set(blockKey, [stepIdx]);
    else if (list.at(-1) !== stepIdx) list.push(stepIdx);
  }

  /** Record the effects of one applied operation in listed order. */
  record(step: BatchAppliedStep): void {
    const {
      ops,
      before,
      after,
      hasLiveParagraph,
      candidateRemovedIds,
      insertedAfterSnapshotId,
      paragraphIdentity,
    } = step;
    const effects =
      step.effects ??
      (before !== undefined
        ? measureStepEffects(before, this.story, ops)
        : undefined);
    const startIdx = this.opsLog.length;
    for (const [index, op] of ops.entries()) {
      const targetStory = opTargetStory(op);
      if (
        targetStory !== undefined &&
        !sameStory(packageStoryOf(targetStory), this.story)
      )
        continue;
      const effect = effects?.at(index);
      const stepIdx = this.opsLog.length;
      const recorded: RecordedOp = { op, effect };
      this.opsLog.push(recorded);
      for (const key of opBlockKeys(op, effect)) {
        this.indexStepForBlock(key, stepIdx);
      }
      this.applyIdentityEffect(op, effect, recorded, stepIdx, {
        ...(after === undefined ? {} : { after }),
        ...(hasLiveParagraph === undefined ? {} : { hasLiveParagraph }),
        ...(candidateRemovedIds === undefined ? {} : { candidateRemovedIds }),
        ...(insertedAfterSnapshotId === undefined
          ? {}
          : { insertedAfterSnapshotId }),
        ...(paragraphIdentity === undefined ? {} : { paragraphIdentity }),
      });
    }
    // If a final-deletion step cleared and then retired the final paragraph
    // (`deletedFinalHoldsPrevious`), mark every op of this step with the live
    // id it deletes so points and ranges hit one uniform rule.
    if (paragraphIdentity?.type === "deletedFinalHoldsPrevious") {
      const deletedFinal = new Set([idKey(paragraphIdentity.blockId)]);
      for (let i = startIdx; i < this.opsLog.length; i += 1) {
        const entry = this.opsLog[i];
        if (entry !== undefined && entry.deletedLiveIds === undefined) {
          entry.deletedLiveIds = deletedFinal;
        }
      }
    }
  }

  private applyIdentityEffect(
    op: DocumentOp,
    effect: SequencedOpEffect | undefined,
    recorded: RecordedOp,
    stepIdx: number,
    meta: Pick<
      BatchAppliedStep,
      | "after"
      | "hasLiveParagraph"
      | "candidateRemovedIds"
      | "insertedAfterSnapshotId"
      | "paragraphIdentity"
    >,
  ): void {
    switch (op.type) {
      case DOCUMENT_OP_TYPES.DELETE_BLOCKS: {
        if (op.revision !== undefined) {
          this.reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
          return;
        }
        const identity = meta.paragraphIdentity;
        if (identity?.type === "deletedFinalHoldsPrevious") {
          const deletedFinal = this.paragraphByLiveId.get(
            idKey(identity.blockId),
          );
          const retired = this.paragraphByLiveId.get(
            idKey(identity.retiredBlockId),
          );
          if (deletedFinal !== undefined && retired !== undefined) {
            const deletedLive = new Set<string>([idKey(deletedFinal.id)]);
            this.removeBlock(deletedFinal);
            const retiredOldKey = idKey(retired.id);
            recorded.deletedLiveIds = deletedLive;
            recorded.renamedLiveBlock = {
              fromKey: retiredOldKey,
              toId: identity.blockId,
            };
            this.indexStepForBlock(retiredOldKey, stepIdx);
            this.indexStepForBlock(idKey(deletedFinal.id), stepIdx);
            this.paragraphByLiveId.delete(retiredOldKey);
            retired.id = identity.blockId;
            this.paragraphByLiveId.set(idKey(retired.id), retired);
            return;
          }
        }
        const selected = op.blockIds
          .map((id) => this.paragraphByLiveId.get(idKey(id)))
          .filter((p): p is TrackedParagraph => p !== undefined);
        if (selected.length === 0) return;
        const first = selected.at(0);
        const last = selected.at(-1);
        if (first === undefined || last === undefined) return;
        const list = this.containers.get(first.containerKey);
        if (list === undefined) return;
        const firstIdx = list.indexOf(first);
        const lastIdx = list.indexOf(last);
        if (firstIdx < 0 || lastIdx < 0) return;

        // Per DeleteBlocksOp contract: at the end of a block list, the last
        // selected paragraph survives, taking the preceding paragraph's content
        // and keeping its own id; without a preceding paragraph it empties.
        if (lastIdx === list.length - 1) {
          const prev = list[firstIdx - 1];
          if (prev?.kind === "paragraph") {
            const deletedLive = new Set<string>();
            for (const target of selected) {
              deletedLive.add(idKey(target.id));
              this.removeBlock(target);
            }
            const prevOldKey = idKey(prev.id);
            recorded.deletedLiveIds = deletedLive;
            recorded.renamedLiveBlock = { fromKey: prevOldKey, toId: last.id };
            this.indexStepForBlock(prevOldKey, stepIdx);
            this.paragraphByLiveId.delete(prevOldKey);
            prev.id = last.id;
            this.paragraphByLiveId.set(idKey(prev.id), prev);
            return;
          }
          // No preceding paragraph: every selected paragraph except the last
          // is removed, and the last stays in place, emptied.
          const deletedLive = new Set<string>();
          for (const target of selected.slice(0, -1)) {
            deletedLive.add(idKey(target.id));
            this.removeBlock(target);
          }
          if (deletedLive.size > 0) recorded.deletedLiveIds = deletedLive;
          recorded.emptiedLiveId = idKey(last.id);
          return;
        }

        const deletedLive = new Set<string>();
        for (const target of selected) {
          deletedLive.add(idKey(target.id));
          this.removeBlock(target);
        }
        recorded.deletedLiveIds = deletedLive;
        return;
      }
      case DOCUMENT_OP_TYPES.DELETE_TABLE: {
        if (op.revision !== undefined) return;
        const cellPara = this.paragraphByLiveId.get(idKey(op.blockId));
        if (cellPara === undefined) return;
        const table = this.tableByCellContainer.get(cellPara.containerKey);
        if (table === undefined) return;
        const deletedLive = this.removeTable(table);
        for (const key of deletedLive) this.indexStepForBlock(key, stepIdx);
        recorded.deletedLiveIds = deletedLive;
        return;
      }
      case DOCUMENT_OP_TYPES.JOIN_BLOCKS: {
        if (op.revision !== undefined) {
          this.reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
          return;
        }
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
          recorded.deletedLiveIds = new Set([idKey(second.id)]);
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
          this.prependPutAfter(split.key, [created.key]);
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_BLOCKS: {
        const slot = this.resolveInsertionSlot(op.at);
        if (slot === undefined) return;
        const added: TrackedBlock[] = [];
        for (const block of op.blocks) {
          const tracked = this.registerBlock(block, slot.containerKey);
          if (tracked !== undefined) added.push(tracked);
        }
        if (added.length === 0) return;
        slot.list.splice(slot.insertAt, 0, ...added);
        if (meta.insertedAfterSnapshotId !== undefined) {
          const anchorKey = idKey(meta.insertedAfterSnapshotId);
          const anchorPara = this.paragraphByKey.get(anchorKey);
          const isFinalRotationBeforeSelf =
            op.at.type === "before" &&
            anchorPara !== undefined &&
            idKey(op.at.blockId) === idKey(anchorPara.id);
          if (!isFinalRotationBeforeSelf) {
            this.recordPutAfter(
              anchorKey,
              added.map(({ key }) => key),
            );
          }
        }
        return;
      }
      case DOCUMENT_OP_TYPES.INSERT_TABLE: {
        const slot = this.resolveInsertionSlot(op.at);
        if (slot === undefined) return;
        const table = this.registerTable(op.table, slot.containerKey);
        slot.list.splice(slot.insertAt, 0, table);
        if (meta.insertedAfterSnapshotId !== undefined) {
          this.recordPutAfter(idKey(meta.insertedAfterSnapshotId), [table.key]);
        }
        return;
      }
      // Operations that change no block identity or container block list.
      case DOCUMENT_OP_TYPES.INSERT_TEXT:
      case DOCUMENT_OP_TYPES.INSERT_CONTENT:
      case DOCUMENT_OP_TYPES.DELETE_RANGE:
      case DOCUMENT_OP_TYPES.SET_RUN_PROPS:
      case DOCUMENT_OP_TYPES.SPLIT_INLINE:
      case DOCUMENT_OP_TYPES.JOIN_INLINE:
      case DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS:
      case DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW:
      case DOCUMENT_OP_TYPES.SET_REVISION_INFO:
      case DOCUMENT_OP_TYPES.CREATE_COMMENT:
      case DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT:
      case DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION:
      case DOCUMENT_OP_TYPES.DELETE_COMMENT:
      case DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE:
      case DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE:
      case DOCUMENT_OP_TYPES.DELETE_NUMBERING_INSTANCE:
      case DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT:
      case DOCUMENT_OP_TYPES.SET_SECTION_PROPS:
      case DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES:
      case DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL:
      case DOCUMENT_OP_TYPES.SET_DRAWING:
      case DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP:
      case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
      case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
      case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
      case DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER:
      case DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER:
      case DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS:
      case DOCUMENT_OP_TYPES.ADD_NOTE:
      case DOCUMENT_OP_TYPES.REMOVE_NOTE:
      case DOCUMENT_OP_TYPES.REPLACE_INLINE:
        return;
      case DOCUMENT_OP_TYPES.RESOLVE_REVISION: {
        this.reconcileRemovedParagraphs(op, effect, meta, recorded, stepIdx);
        return;
      }
      // Structural operations not yet wired to the translator: fail loudly.
      case DOCUMENT_OP_TYPES.REPLACE_BLOCKS:
      case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS:
      case DOCUMENT_OP_TYPES.INSERT_ROW:
      case DOCUMENT_OP_TYPES.DELETE_ROW:
      case DOCUMENT_OP_TYPES.SET_TABLE_ROWS:
      case DOCUMENT_OP_TYPES.INSERT_COLUMN:
      case DOCUMENT_OP_TYPES.DELETE_COLUMN:
      case DOCUMENT_OP_TYPES.MERGE_CELLS:
      case DOCUMENT_OP_TYPES.SPLIT_CELL:
      case DOCUMENT_OP_TYPES.SET_TABLE_GRID:
      case DOCUMENT_OP_TYPES.SET_TABLE:
        panic(
          "BatchAddressTranslator does not yet translate this structural operation",
          { type: op.type },
        );
      default: {
        const exhaustive: never = op;
        return exhaustive;
      }
    }
  }

  private reconcileRemovedParagraphs(
    op: DocumentOp,
    effect: SequencedOpEffect | undefined,
    meta: Pick<
      BatchAppliedStep,
      "after" | "hasLiveParagraph" | "candidateRemovedIds" | "paragraphIdentity"
    >,
    recorded: RecordedOp,
    stepIdx: number,
  ): void {
    // A tracked deletion/join or `RESOLVE_REVISION` retracting a same-author
    // pending insertion can remove paragraphs (or rename the preceding
    // paragraph under `deletedFinalHoldsPrevious`) immediately. Check only
    // the operation's own candidate targets (O(1) per op, never walking the
    // whole story).
    const isLive =
      meta.hasLiveParagraph ??
      (meta.after !== undefined
        ? (id: string) =>
            locateParagraphThroughTextBoxes(meta.after!, this.story, id) !==
            undefined
        : undefined);
    if (isLive === undefined) return;
    const candidateKeys = new Set<string>(opBlockKeys(op, effect));
    if (meta.candidateRemovedIds !== undefined) {
      for (const id of meta.candidateRemovedIds) candidateKeys.add(idKey(id));
    }
    const identity = meta.paragraphIdentity;
    if (identity !== undefined) {
      candidateKeys.add(idKey(identity.blockId));
      if (
        identity.type === "joined" ||
        identity.type === "deletedFinalHoldsPrevious"
      ) {
        candidateKeys.add(idKey(identity.retiredBlockId));
      }
    }
    // For `RESOLVE_REVISION`, a retracted pending insertion can also retire an
    // immediate neighbor of the targeted paragraph.
    if (op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION) {
      for (const key of [...candidateKeys]) {
        const para = this.paragraphByLiveId.get(key);
        if (para === undefined) continue;
        const list = this.containers.get(para.containerKey);
        if (list === undefined) continue;
        const at = list.indexOf(para);
        const prev = at > 0 ? list[at - 1] : undefined;
        const next = at >= 0 ? list[at + 1] : undefined;
        if (prev?.kind === "paragraph") candidateKeys.add(idKey(prev.id));
        if (next?.kind === "paragraph") candidateKeys.add(idKey(next.id));
      }
    }
    const removed: TrackedParagraph[] = [];
    for (const key of candidateKeys) {
      const para = this.paragraphByLiveId.get(key);
      if (para !== undefined && !isLive(para.id)) removed.push(para);
    }
    if (removed.length === 0) return;
    const deletedLive = new Set<string>();
    const retired =
      identity?.type === "deletedFinalHoldsPrevious"
        ? removed.find((p) => idKey(p.id) === idKey(identity.retiredBlockId))
        : undefined;
    for (const para of removed) {
      if (para === retired) continue;
      const liveKey = idKey(para.id);
      deletedLive.add(liveKey);
      this.indexStepForBlock(liveKey, stepIdx);
      this.removeBlock(para);
    }
    if (
      retired !== undefined &&
      identity?.type === "deletedFinalHoldsPrevious"
    ) {
      const surviving = this.paragraphByLiveId.get(idKey(identity.blockId));
      if (surviving !== undefined) {
        deletedLive.add(idKey(surviving.id));
        this.removeBlock(surviving);
        const retiredOldKey = idKey(retired.id);
        recorded.deletedLiveIds = deletedLive;
        recorded.renamedLiveBlock = {
          fromKey: retiredOldKey,
          toId: identity.blockId,
        };
        this.indexStepForBlock(retiredOldKey, stepIdx);
        this.indexStepForBlock(idKey(surviving.id), stepIdx);
        this.paragraphByLiveId.delete(retiredOldKey);
        retired.id = identity.blockId;
        this.paragraphByLiveId.set(idKey(retired.id), retired);
        return;
      }
      // If `surviving` was already removed above, retire `retired` too.
      const retiredKey = idKey(retired.id);
      deletedLive.add(retiredKey);
      this.indexStepForBlock(retiredKey, stepIdx);
      this.removeBlock(retired);
    }
    recorded.deletedLiveIds = deletedLive;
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

  private removeTable(table: TrackedTable): Set<string> {
    const deletedLive = new Set<string>();
    this.removeBlock(table);
    for (const cellKey of table.cellContainerKeys) {
      const blocks = this.containers.get(cellKey);
      if (blocks !== undefined) {
        for (const child of [...blocks]) {
          if (child.kind === "table") {
            for (const id of this.removeTable(child)) deletedLive.add(id);
          } else {
            if (child.kind === "paragraph") deletedLive.add(idKey(child.id));
            this.removeBlock(child);
          }
        }
      }
      this.containers.delete(cellKey);
      this.tableByCellContainer.delete(cellKey);
    }
    return deletedLive;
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

  private prependPutAfter(anchorKey: string, keys: readonly string[]): void {
    const existing = this.putAfter.get(anchorKey);
    if (existing === undefined) this.putAfter.set(anchorKey, [...keys]);
    else existing.unshift(...keys);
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
    let current: TextRange = {
      story: this.story,
      blockId: snapshotBlockId,
      from: start,
      to: end,
    };
    let cursor = -1;
    for (;;) {
      const currentKey = idKey(current.blockId);
      const indices = this.opsByBlock.get(currentKey);
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.opsLog[nextIdx] ?? panic("Missing recorded batch op", { nextIdx });
      if (
        entry.deletedLiveIds?.has(currentKey) ||
        entry.emptiedLiveId === currentKey
      )
        return { status: "removedContent" };
      if (entry.renamedLiveBlock?.fromKey === currentKey) {
        current = {
          story: current.story,
          blockId: entry.renamedLiveBlock.toId,
          from: current.from,
          to: current.to,
        };
        cursor = nextIdx;
        continue;
      }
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
   * position (contract 3.2). Uses one uniform live-deletion check across all
   * deletion forms: if an entry deletes the live paragraph the point is in, it
   * returns `missingBlock`.
   */
  translatePoint(
    snapshotBlockId: string,
    offset: number,
    zeroWidthBefore?: number,
  ): TranslationResult<LivePointAddress> {
    let point: TextPosition = {
      story: this.story,
      blockId: snapshotBlockId,
      offset,
      ...(zeroWidthBefore === undefined ? {} : { zeroWidthBefore }),
    };
    let cursor = -1;
    for (;;) {
      const currentKey = idKey(point.blockId);
      const indices = this.opsByBlock.get(currentKey);
      if (indices === undefined) break;
      const nextIdx = firstGreater(indices, cursor);
      if (nextIdx < 0) break;
      const entry =
        this.opsLog[nextIdx] ?? panic("Missing recorded batch op", { nextIdx });
      if (entry.deletedLiveIds?.has(currentKey))
        return { status: "missingBlock" };
      if (entry.emptiedLiveId === currentKey) {
        if (point.offset === 0) {
          cursor = nextIdx;
          continue;
        }
        return { status: "removedContent" };
      }
      if (entry.renamedLiveBlock?.fromKey === currentKey) {
        point = {
          story: point.story,
          blockId: entry.renamedLiveBlock.toId,
          offset: point.offset,
          ...(point.zeroWidthBefore === undefined
            ? {}
            : { zeroWidthBefore: point.zeroWidthBefore }),
        };
        cursor = nextIdx;
        continue;
      }
      const { op, effect } = entry;
      if (
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE &&
        op.revision === undefined &&
        idKey(op.from.blockId) === currentKey &&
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

  private isNestedTable(block: TrackedBlock): boolean {
    return (
      block.kind === "table" &&
      this.tableByCellContainer.has(block.containerKey)
    );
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
    if (gone.before !== undefined) {
      const beforeBlock = this.blockByKey.get(gone.before);
      if (
        beforeBlock !== undefined &&
        this.isNestedTable(beforeBlock) &&
        gone.after !== undefined
      ) {
        return this.gapBefore(gone.after);
      }
      return this.gapAfter(gone.before);
    }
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
    if (gone.after !== undefined) {
      const afterBlock = this.blockByKey.get(gone.after);
      if (
        afterBlock !== undefined &&
        this.isNestedTable(afterBlock) &&
        gone.before !== undefined
      ) {
        return this.gapAfter(gone.before);
      }
      return this.gapBefore(gone.after);
    }
    const last = this.containers.get(gone.containerKey)?.at(-1);
    if (last === undefined) return { status: "missingBlock" };
    const address = this.gapAddressOf(last, "after");
    return address === undefined
      ? { status: "missingBlock" }
      : { status: "ok", address };
  }
}
