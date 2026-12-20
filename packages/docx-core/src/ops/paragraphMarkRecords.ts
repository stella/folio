/**
 * The tracked changes a paragraph mark states more than once: several records
 * of one addition or one removal, and those its formatting change records the
 * mark had before it (`w:pPr/w:rPr/w:rPrChange/w:rPr`). How deciding one of
 * them, or that formatting change, decides or brings back the others.
 */
import { Result } from "better-result";

import type {
  Paragraph,
  ParagraphMarkChange,
  ParagraphMarkRecord,
} from "../model/content";
import {
  PARAGRAPH_MARK_SIDES,
  paragraphMarkDeletionRecords,
  paragraphMarkOf,
  paragraphMarkOwnRecords,
  paragraphMarkRecords,
} from "../model/paragraphMarkRecords";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import { selectRestatedRecords } from "./restatedRecords";
import { type ResolveRevisionOp, REVISION_DECISIONS } from "./types";

const pendingChange = (op: ResolveRevisionOp, message: string) =>
  new DocumentOpRefusal({
    opType: op.type,
    reason: DOCUMENT_OP_REFUSAL_REASONS.PENDING_RUN_PROPERTY_CHANGE,
    message,
  });

const ownMarkRecords = ({ pPrMark }: Paragraph): ParagraphMarkRecord[] =>
  pPrMark === undefined ? [] : paragraphMarkRecords(pPrMark);

/** A mark's revision ids, one group per change of the break, the leading id first. */
const markChangeIds = ({ pPrMark }: Paragraph): number[][] =>
  pPrMark === undefined
    ? []
    : [
        paragraphMarkOwnRecords(pPrMark),
        paragraphMarkDeletionRecords(pPrMark),
      ].flatMap((records) =>
        records.length === 0 ? [] : [records.map(({ info }) => info.id)],
      );

/** Whether a mark states something twice, so a decision has to reach both. */
export const statesMarkRecordsAgain = ({
  pPrMark,
  markPropertyChange,
}: Paragraph): boolean =>
  markPropertyChange?.previousMarkRecords !== undefined ||
  pPrMark?.alsoRecorded !== undefined ||
  pPrMark?.deletion?.alsoRecorded !== undefined;

/** The leading ids of the marks' own changes that `ids` names a record of. */
export const leadingMarkIds = (
  paragraphs: readonly Paragraph[],
  ids: ReadonlySet<number>,
): number[] =>
  paragraphs.flatMap((paragraph) =>
    markChangeIds(paragraph).flatMap((group) =>
      group.some((id) => ids.has(id)) ? group.slice(0, 1) : [],
    ),
  );

const sameKind = (
  own: ParagraphMarkRecord,
  earlier: ParagraphMarkRecord,
): boolean => own.kind === earlier.kind;

/** The earlier records the mark does not state now. */
export const onlyEarlierMarkRecords = (
  paragraph: Paragraph,
): ParagraphMarkRecord[] => {
  const own = ownMarkRecords(paragraph);
  return (paragraph.markPropertyChange?.previousMarkRecords ?? []).filter(
    (earlier) => !own.some((record) => sameKind(record, earlier)),
  );
};

export type MarkRecordSelection = {
  /** The ids to decide first, without the changes that bring a record back. */
  first: number[];
  /** Formatting changes whose rejection brings an earlier record back. */
  restoring: ReadonlySet<number>;
  /** Earlier records to decide once they are back. */
  last: ReadonlySet<number>;
  /** Paragraphs whose snapshot first loses the copies decided here. */
  settled: { paragraph: Paragraph; next: Paragraph }[];
};

/**
 * How `op` decides the paragraphs' mark records. Records of one addition, or
 * of one removal, are decided together, by the leading one. An earlier record
 * of a kind the mark states is that record stated again, decided with it. Any
 * other goes with the snapshot when the formatting change is accepted, and is
 * the mark's own again, undecided, when it is rejected.
 */
export const selectMarkRecords = (
  paragraphs: readonly Paragraph[],
  op: ResolveRevisionOp,
): Result<MarkRecordSelection, DocumentOpRefusal> => {
  const ids = new Set(op.revisionIds);
  const restoring = new Set<number>();
  const last = new Set<number>();
  const settled: MarkRecordSelection["settled"] = [];
  for (const paragraph of paragraphs) {
    const change = paragraph.markPropertyChange;
    const earlier = change?.previousMarkRecords ?? [];
    const own = ownMarkRecords(paragraph);
    selectRestatedRecords({ own, earlier, restates: sameKind }, ids);
    const groups = markChangeIds(paragraph);
    for (const group of groups)
      if (group.some((id) => ids.has(id))) for (const id of group) ids.add(id);
    const left = earlier.filter(
      (record) =>
        !own.some(
          (stated) => sameKind(stated, record) && ids.has(stated.info.id),
        ),
    );
    for (const [, ...rest] of groups) for (const id of rest) ids.delete(id);
    if (change === undefined || earlier.length === 0) continue;
    const alone = onlyEarlierMarkRecords(paragraph);
    const decidesChange = ids.has(change.info.id);
    const selected = alone.filter(({ info }) => ids.has(info.id));
    if (!decidesChange && selected.length > 0)
      return Result.err(
        pendingChange(
          op,
          "Resolve the formatting change that records this earlier change of the paragraph mark first.",
        ),
      );
    for (const { info } of earlier) ids.delete(info.id);
    if (decidesChange) {
      if (op.decision !== REVISION_DECISIONS.REJECT || alone.length === 0)
        continue;
      ids.delete(change.info.id);
      restoring.add(change.info.id);
      for (const { info } of selected) last.add(info.id);
    }
    if (left.length === earlier.length) continue;
    const { previousMarkRecords: _decided, ...rest } = change;
    settled.push({
      paragraph,
      next: {
        ...paragraph,
        markPropertyChange:
          left.length === 0 ? rest : { ...rest, previousMarkRecords: left },
      },
    });
  }
  return Result.ok({ first: [...ids], restoring, last, settled });
};

/** What a mark records beside its tracked changes. */
const markProvenance = (mark: ParagraphMarkChange) => {
  const {
    kind: _kind,
    info: _info,
    alsoRecorded: _alsoRecorded,
    deletion: _deletion,
    ...provenance
  } = mark;
  return provenance;
};

type RestoreEarlierRecordsOptions = {
  /** The paragraph before its formatting change is rejected. */
  paragraph: Paragraph;
  op: ResolveRevisionOp;
};

/**
 * The mark once its formatting change is rejected, its earlier records back
 * on it. An addition does not come back beside another the mark has pending,
 * nor a removal beside another: the pending one is decided first.
 */
export const markWithEarlierRecords = ({
  paragraph,
  op,
}: RestoreEarlierRecordsOptions): Result<
  ParagraphMarkChange | undefined,
  DocumentOpRefusal
> => {
  const mark = paragraph.pPrMark;
  const own = ownMarkRecords(paragraph);
  const provenance = mark === undefined ? {} : markProvenance(mark);
  // What a removal records beside itself has no place next to an addition.
  const isFixed =
    mark !== undefined &&
    PARAGRAPH_MARK_SIDES[mark.kind] === "removed" &&
    Object.keys(provenance).length > 0;
  const sides = new Set(own.map(({ kind }) => PARAGRAPH_MARK_SIDES[kind]));
  const back: ParagraphMarkRecord[] = [];
  for (const record of onlyEarlierMarkRecords(paragraph)) {
    if (isFixed || sides.has(PARAGRAPH_MARK_SIDES[record.kind]))
      return Result.err(
        pendingChange(
          op,
          "Resolve the paragraph mark's own change before rejecting its formatting change.",
        ),
      );
    back.push(record);
  }
  if (back.length === 0) return Result.ok(mark);
  const restored = paragraphMarkOf([...own, ...back]);
  return Result.ok(
    restored === undefined ? undefined : { ...restored, ...provenance },
  );
};
