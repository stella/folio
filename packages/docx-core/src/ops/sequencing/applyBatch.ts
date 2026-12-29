import { panic, Result } from "better-result";

import type {
  BlockContent,
  Document,
  Paragraph,
  TableStructuralChangeInfo,
} from "../../model/document";
import {
  applyClientBatchOps,
  applyDocumentOps,
  CLIENT_BATCH_PURPOSES,
} from "../apply";
import { type ParagraphLocation, storyBody, storyParagraphs } from "../blocks";
import { gapBeforeAll } from "../gaps";
import { IDENTITY_SPACES, identityKeysIn, idKey, slotKey } from "../ids";
import {
  compareGaps,
  type Gap,
  leafSpans,
  spanningRecords,
  zeroWidthLeavesAt,
} from "../leaves";
import { itemBefore } from "../listItems";
import { paragraphLength } from "../offsets";
import type { DocumentOpRefusal } from "../refusal";
import { newHalfOfSplit } from "../splitHalf";
import {
  type DeleteRangeOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InsertBlocksOp,
  type InsertContentOp,
  type RevisionAbsorption,
  type SetRunPropsOp,
} from "../types";
import type { ClientBatchOps } from "./clientBatchKinds";
import { dependentChanges } from "./dependentContent";
import {
  NO_SEQUENCED_EFFECT,
  type SequencedBatch,
  sequencedEffectType,
} from "./envelope";
import { blockScopedEffect, TOUCHED_BLOCKS_EFFECT } from "./scope";
import type { BatchAbsorptions, BatchSplitLengths } from "./transform";

type AppliedBatch = {
  retired?: Set<string>;
  document: Document;
  inverse: readonly DocumentOp[];
  effects: NonNullable<SequencedBatch["effects"]>;
  /**
   * The revisions each operation joined into another one, by operation. A
   * sequencer and its clients measure them where they apply a batch and hand
   * them to `transformBatch`; no batch carries them.
   */
  absorbedRevisions: BatchAbsorptions;
  /** The paragraph lengths the batch's splits found, measured the same way. */
  splitLengths: BatchSplitLengths;
};

// The ids held in the paragraph an insertion addresses.
const paragraphIdentities = (
  document: Document,
  op: InsertContentOp,
): string[] =>
  identityKeysIn(
    storyParagraphs(storyBody(document, op.at.story)).find(
      ({ paragraph }) =>
        paragraph.paraId !== undefined &&
        idKey(paragraph.paraId) === idKey(op.at.blockId),
    )?.paragraph ?? [],
  );

/**
 * Whether an insertion cut an identified record: its paragraph holds an id
 * that neither it, the inserted content nor the insertion's own revision
 * held before.
 */
const cutIdentified = (
  before: Document,
  after: Document,
  op: InsertContentOp,
): boolean => {
  const known = new Set([
    ...paragraphIdentities(before, op),
    ...identityKeysIn(op.slice.content),
    ...(op.revision === undefined
      ? []
      : [slotKey({ space: IDENTITY_SPACES.REVISION, id: op.revision.id })]),
  ]);
  return paragraphIdentities(after, op).some((key) => !known.has(key));
};

const formatParagraph = (document: Document, op: SetRunPropsOp) =>
  storyParagraphs(storyBody(document, op.from.story)).find(
    ({ paragraph }) =>
      paragraph.paraId !== undefined &&
      idKey(paragraph.paraId) === idKey(op.from.blockId),
  )?.paragraph;

/**
 * The records a direct format cuts at both of its ends, outermost first, by
 * their gaps before it: those holding leaves on both sides of its range
 * before the format and no longer after it. Undefined for a tracked format,
 * one carrying an inverse's preconditions or joins, and one that cuts none.
 */
const cutRecords = (
  before: Document,
  after: Document,
  op: SetRunPropsOp,
): { from: Gap; to: Gap; keptMark?: Gap }[] | undefined => {
  if (
    op.revision !== undefined ||
    op.expected !== undefined ||
    op.joinStart !== undefined ||
    op.joinEnd !== undefined ||
    idKey(op.from.blockId) !== idKey(op.to.blockId)
  )
    return undefined;
  const original = formatParagraph(before, op);
  const formatted = formatParagraph(after, op);
  if (original === undefined || formatted === undefined) return undefined;
  // Read as `rejoinedOverFormat` in `rebase.ts` reads the range, without
  // its paragraph: an unnamed end stands before the zero-width leaves.
  const gaps = [op.from, op.to].map(gapBeforeAll);
  // Formatting cuts records from the innermost out and never one around
  // the runs, so the records still spanning the range lead the chain.
  const cut = spanningRecords(original.content, gaps, 0, 2).slice(
    spanningRecords(formatted.content, gaps, 0, 2).length,
  );
  if (cut.length === 0) return undefined;
  const leaves = leafSpans(original.content);
  const { story } = op.from;
  const noteKind =
    story !== "main" && (story.kind === "footnote" || story.kind === "endnote")
      ? story.kind
      : undefined;
  return cut.map((record) => {
    const held = leaves.filter(
      ({ node, ancestors }) => node === record || ancestors.includes(record),
    );
    const first = held.at(0);
    const last = held.at(-1);
    if (first === undefined || last === undefined)
      return panic("A record holding leaves on both sides holds a leaf.");
    // The note's own mark, which a direct deletion keeps (see `keptMark`).
    const mark = held.find(
      ({ node }) => node.type === "noteMarker" && node.kind === noteKind,
    );
    return mark === undefined
      ? { from: first.before, to: last.after }
      : { from: first.before, to: last.after, keptMark: mark.before };
  });
};

/**
 * The gap before the note's own reference mark a direct deletion within
 * one note paragraph holds, which the deletion keeps; undefined for any
 * other deletion.
 */
const keptMark = (document: Document, op: DeleteRangeOp): Gap | undefined => {
  const { story } = op.from;
  if (
    op.revision !== undefined ||
    story === "main" ||
    (story.kind !== "footnote" && story.kind !== "endnote") ||
    idKey(op.from.blockId) !== idKey(op.to.blockId)
  )
    return undefined;
  const paragraph = storyParagraphs(storyBody(document, story)).find(
    ({ paragraph: candidate }) =>
      candidate.paraId !== undefined &&
      idKey(candidate.paraId) === idKey(op.from.blockId),
  )?.paragraph;
  if (paragraph === undefined) return undefined;
  // Read as `mapPoint` reads the deletion, without its paragraph: an
  // unnamed start before the zero-width leaves, so a mark there counts as
  // kept and a point the deletion closes up lands past it.
  const from = gapBeforeAll(op.from);
  const to = gapBeforeAll(op.to);
  return leafSpans(paragraph.content).find(
    ({ node, before, after }) =>
      node.type === "noteMarker" &&
      node.kind === story.kind &&
      compareGaps(from, before) <= 0 &&
      compareGaps(after, to) <= 0,
  )?.before;
};

/** Capture position facts before each operation, including within an atomic batch. */
export const applyBatch = (
  document: Document,
  ops: readonly DocumentOp[],
): Result<AppliedBatch, DocumentOpRefusal> =>
  batchWith(applyDocumentOps, document, ops);

/**
 * {@link applyBatch} for a batch of a client change, by its kind's purpose
 * (`CLIENT_BATCH_PURPOSES`): what the batch leaves and its effects. A batch that
 * applies strictly goes through `applyEdits`, which a client passes from its
 * sequencing kernel. No inverse, since a client change is folded, never
 * undone.
 */
export const applyClientBatch = (
  document: Document,
  { kind, ops }: ClientBatchOps,
  applyEdits: typeof applyBatch = applyBatch,
): Result<Omit<AppliedBatch, "inverse">, DocumentOpRefusal> =>
  (CLIENT_BATCH_PURPOSES[kind] === "apply"
    ? applyEdits(document, ops)
    : batchWith(
        (current, batchOps) =>
          applyClientBatchOps(current, { kind, ops: batchOps }),
        document,
        ops,
      )
  ).map(({ document: left, effects, absorbedRevisions, splitLengths }) => ({
    document: left,
    effects,
    absorbedRevisions,
    splitLengths,
  }));

/** The revisions a paragraph's mark records: the mark, its deletion, the one it took over. */
const markRevisionIds = (paragraph: Paragraph | undefined): number[] => {
  const mark = paragraph?.pPrMark;
  if (mark === undefined) return [];
  return [
    mark.info.id,
    ...(mark.deletion === undefined ? [] : [mark.deletion.info.id]),
    ...(mark.takenOverMark === undefined ? [] : [mark.takenOverMark]),
  ];
};

/** The row and cell revisions of the tables on the way down to a paragraph. */
const holdingTableRevisionIds = (
  blocks: readonly BlockContent[],
  location: ParagraphLocation,
): number[] => {
  const ids: number[] = [];
  const change = (info: TableStructuralChangeInfo | undefined): void => {
    if (info !== undefined) ids.push(info.info.id);
  };
  let list: readonly BlockContent[] = blocks;
  for (const step of location.list) {
    const block = list.at(step.block);
    if (step.kind === "tableCell" && block?.type === "table") {
      const row = block.rows.at(step.row);
      const cell = row?.cells.at(step.cell);
      change(row?.structuralChange);
      change(cell?.structuralChange);
      list = cell?.content ?? [];
    } else if (
      (step.kind === "blockSdt" && block?.type === "blockSdt") ||
      (step.kind === "blockCustomXml" && block?.type === "blockCustomXml")
    ) {
      list = block.content;
    } else {
      return ids;
    }
  }
  return ids;
};

/**
 * The revisions a direct insertion before or after a paragraph borders: see
 * the `insertBlocks` sequenced effect. A tracked insertion records them too;
 * its own revision refuses a concurrent decision first.
 */
const borderingRevisionIds = (
  document: Document,
  op: InsertBlocksOp,
): number[] => {
  if (op.at.type !== "before" && op.at.type !== "after") return [];
  const anchorId = idKey(op.at.blockId);
  const body = storyBody(document, op.story);
  const paragraphs = storyParagraphs(body);
  const index = paragraphs.findIndex(
    ({ paragraph }) =>
      paragraph.paraId !== undefined && idKey(paragraph.paraId) === anchorId,
  );
  const anchor = paragraphs.at(index);
  if (index < 0 || anchor === undefined) return [];
  const before = itemBefore(paragraphs, index)?.paragraph;
  return [
    ...new Set([
      ...markRevisionIds(anchor.paragraph),
      ...markRevisionIds(before),
      ...holdingTableRevisionIds(body.content, anchor),
    ]),
  ].sort((left, right) => left - right);
};

const batchWith = (
  applyOps: typeof applyDocumentOps,
  document: Document,
  ops: readonly DocumentOp[],
): Result<AppliedBatch, DocumentOpRefusal> => {
  let current = document;
  const retired = ops.length > 1 ? new Set<string>() : undefined;
  const inverses: (readonly DocumentOp[])[] = [];
  const effects: NonNullable<SequencedBatch["effects"]>[number][] = [];
  const absorbedRevisions: (readonly RevisionAbsorption[])[] = [];
  const splitLengths: (number | undefined)[] = [];
  for (const op of ops) {
    let effect: NonNullable<SequencedBatch["effects"]>[number] = {
      type: NO_SEQUENCED_EFFECT,
    };
    let splitLength: number | undefined;
    if (op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK) {
      const paragraph = storyParagraphs(storyBody(current, op.at.story)).find(
        ({ paragraph: candidate }) => candidate.paraId === op.at.blockId,
      )?.paragraph;
      if (paragraph !== undefined) {
        splitLength = paragraphLength(paragraph);
        effect = {
          type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
          newHalf: newHalfOfSplit({
            newHalf: op.newHalf,
            offset: op.at.offset,
            length: splitLength,
          }),
        };
      }
    }
    if (op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS) {
      const paragraph = storyParagraphs(storyBody(current, op.story)).find(
        ({ paragraph: candidate }) => candidate.paraId === op.blockId,
      )?.paragraph;
      if (paragraph !== undefined) {
        const firstLength = paragraphLength(paragraph);
        const leaves = op.revision
          ? 0
          : zeroWidthLeavesAt(paragraph.content, firstLength).length;
        effect = {
          type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
          firstLength,
          ...(leaves === 0 ? {} : { firstZeroWidth: leaves }),
        };
      }
    }
    if (
      op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS &&
      sequencedEffectType(op) === DOCUMENT_OP_TYPES.INSERT_BLOCKS
    ) {
      effect = {
        type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
        borderingRevisionIds: borderingRevisionIds(current, op),
      };
    }
    const applied = applyOps(current, [op]);
    if (applied.isErr()) {
      return Result.err(applied.error);
    }
    if (op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT) {
      const paragraph = storyParagraphs(storyBody(current, op.at.story)).find(
        ({ paragraph: candidate }) =>
          candidate.paraId !== undefined &&
          idKey(candidate.paraId) === idKey(op.at.blockId),
      )?.paragraph;
      effect = {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        cutIdentified: cutIdentified(current, applied.value.document, op),
        ...(paragraph === undefined
          ? {}
          : { paragraphLength: paragraphLength(paragraph) }),
      };
    } else if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE) {
      const mark = keptMark(current, op);
      effect = {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        ...(mark === undefined ? {} : { keptMark: mark }),
      };
    } else if (op.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS) {
      const cut = cutRecords(current, applied.value.document, op);
      effect = {
        type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
        ...(cut === undefined ? {} : { cutRecords: cut }),
      };
    } else if (
      op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS ||
      op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION
    ) {
      const { modified, inserted, removed } = applied.value.touched;
      effect = {
        type: TOUCHED_BLOCKS_EFFECT,
        blockIds: [...new Set([...modified, ...inserted, ...removed])],
      };
    } else if (sequencedEffectType(op) === TOUCHED_BLOCKS_EFFECT) {
      effect = blockScopedEffect(
        current,
        applied.value.document,
        op,
        applied.value.touched,
      );
    }
    // A later operation can reuse a removed paragraph, note or thread id.
    if (retired) {
      const delta = dependentChanges(current, applied.value.document, [op]);
      for (const key of delta.removed) retired.add(key);
    }
    current = applied.value.document;
    inverses.push(applied.value.inverse);
    effects.push(effect);
    absorbedRevisions.push(applied.value.touched.absorbedRevisions ?? []);
    splitLengths.push(splitLength);
  }
  return Result.ok({
    document: current,
    ...(retired ? { retired } : {}),
    inverse: inverses.reverse().flat(),
    effects,
    absorbedRevisions,
    splitLengths,
  });
};
