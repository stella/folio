/**
 * Text a pending edit typed, once the edit no longer stands: what of it was
 * still there, and where that place is now. The client follows it over every
 * change until its author's session types it again, as an edit of its own.
 */
import type {
  Document,
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
  TextFormatting,
} from "../../model/document";
import { storyParagraphs } from "../blocks";
import { equalForStaleness } from "../equality";
import { idKey } from "../ids";
import {
  childrenOf,
  inlineWidth,
  isInlineContainer,
  isRemovedRevision,
  paragraphLength,
  runContentWidth,
} from "../offsets";
import { documentStories, findStoryBody } from "../stories";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InsertContentOp,
  type TextPosition,
} from "../types";
import type { DocumentBatch, SequencedBatch } from "./envelope";
import type { SequencingKernel } from "./kernel";
import { insertionWidth, isInlineInsertion, sameParagraph } from "./points";
import { transformPosition } from "./position";
import { restoredText } from "./restoreTransform";

/** One piece of the text, in one formatting. */
export type ReturningRun = {
  /** A tab reads as a tab character, a line break as a line feed. */
  readonly text: string;
  readonly formatting?: TextFormatting;
};

/** Text of an edit that no longer stands, as its author's session types it again. */
export type ReturningText = {
  /** Where it goes in the client's document now. */
  readonly at: TextPosition;
  readonly runs: readonly ReturningRun[];
  /** Whose suggestion it was; absent for direct text. */
  readonly author?: string;
};

type Span = { from: TextPosition; to: TextPosition };

type Typed = Span & { author: string | undefined };

/** Text a refused edit typed is only text: anything else is not typed again. */
const runText = (content: RunContent): string | undefined => {
  switch (content.type) {
    case "text":
      return content.text;
    case "tab":
      return "\t";
    case "break":
      return content.breakType === undefined ||
        content.breakType === "textWrapping"
        ? "\n"
        : undefined;
    default:
      return undefined;
  }
};

const isPlain = (item: ParagraphContent): boolean => {
  if (item.type === "run")
    return item.content.every((content) => runText(content) !== undefined);
  return item.type === "insertion" && item.content.every(isPlain);
};

/** Whose suggestion an insertion is, or that it is nobody's or several's. */
const suggestedBy = ({
  slice,
  revision,
}: InsertContentOp): { author: string | undefined } | undefined => {
  if (revision !== undefined) return { author: revision.author };
  const authors = new Set(
    slice.content.map((item) =>
      item.type === "insertion" ? item.info.author : undefined,
    ),
  );
  const [author] = authors;
  return authors.size === 1 ? { author } : undefined;
};

/** What an operation of a typed edit puts in as text, right after it. */
const typedBy = (op: DocumentOp): Typed | undefined => {
  if (op.type === DOCUMENT_OP_TYPES.INSERT_TEXT)
    return {
      from: op.at,
      to: {
        ...op.at,
        offset: op.at.offset + op.text.length,
        zeroWidthBefore: 0,
      },
      author: op.revision?.author,
    };
  if (
    !isInlineInsertion(op) ||
    op.comments !== undefined ||
    !op.slice.content.every(isPlain)
  )
    return undefined;
  const by = suggestedBy(op);
  return by === undefined
    ? undefined
    : {
        from: op.at,
        to: {
          ...op.at,
          offset: op.at.offset + insertionWidth(op),
          zeroWidthBefore: 0,
        },
        ...by,
      };
};

/**
 * Operations that put neither content nor a paragraph break in: beside them, a
 * typed edit is only text.
 */
const PUTS_NOTHING_IN: ReadonlySet<DocumentOp["type"]> = new Set([
  DOCUMENT_OP_TYPES.DELETE_BLOCKS,
  DOCUMENT_OP_TYPES.DELETE_RANGE,
  DOCUMENT_OP_TYPES.DELETE_TABLE,
  DOCUMENT_OP_TYPES.DELETE_ROW,
  DOCUMENT_OP_TYPES.JOIN_BLOCKS,
  DOCUMENT_OP_TYPES.JOIN_INLINE,
  DOCUMENT_OP_TYPES.SPLIT_INLINE,
  DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
  DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
  DOCUMENT_OP_TYPES.SET_REVISION_INFO,
  DOCUMENT_OP_TYPES.SET_RUN_PROPS,
]);

/**
 * What a span covers once `batch`, one operation, is applied: narrower where
 * it deletes in it, in pieces where it puts something in or splits it.
 * Undefined when the operation leaves an end no offset to follow.
 */
const spanOver = (span: Span, batch: SequencedBatch): Span[] | undefined => {
  const width = span.to.offset - span.from.offset;
  const from = transformPosition(span.from, [batch], "after");
  const to = transformPosition(span.to, [batch], "before");
  if (from === undefined || to === undefined) return undefined;
  if (sameParagraph(from, to) && to.offset - from.offset === width)
    return [{ from, to }];
  if (width <= 1) return [];
  const middle = {
    ...span.from,
    offset: span.from.offset + Math.floor(width / 2),
    zeroWidthBefore: 0,
  };
  const left = spanOver({ from: span.from, to: middle }, batch);
  const right = spanOver({ from: middle, to: span.to }, batch);
  return left === undefined || right === undefined
    ? undefined
    : [...left, ...right];
};

/** One pending edit of a run, as the client applied it. */
export type PendingEdit = {
  batch: DocumentBatch;
  effects: NonNullable<SequencedBatch["effects"]>;
  /** Whether it no longer stands. */
  gone: boolean;
  /** Whether its author typed what it puts in. */
  typed: boolean;
};

const operationsOf = ({ batch, effects }: PendingEdit): SequencedBatch[] =>
  batch.ops.map((op, index) => {
    const effect = effects.at(index);
    return {
      ...batch,
      revision: batch.baseRev + 1,
      ops: [op],
      effects: effect === undefined ? [] : [effect],
    };
  });

/** Runs with neighbours of one formatting made one. */
export const joinedRuns = (runs: readonly ReturningRun[]): ReturningRun[] => {
  const joined: ReturningRun[] = [];
  for (const run of runs) {
    const last = joined.at(-1);
    if (
      last !== undefined &&
      equalForStaleness(last.formatting, run.formatting)
    )
      joined[joined.length - 1] = { ...last, text: last.text + run.text };
    else joined.push(run);
  }
  return joined;
};

/**
 * The runs of a paragraph's text between two offsets, none of what is struck,
 * and what else stands there.
 */
const runsIn = (
  paragraph: Paragraph,
  from: number,
  to: number,
): { runs: ReturningRun[]; others: ParagraphContent["type"][] } => {
  const runs: ReturningRun[] = [];
  const others: ParagraphContent["type"][] = [];
  let offset = 0;
  const readRun = (run: Run, struck: boolean): void => {
    let text = "";
    for (const content of run.content) {
      const width = runContentWidth(content);
      const start = Math.max(from - offset, 0);
      const end = Math.min(to - offset, width);
      offset += width;
      if (start >= end) continue;
      const read = runText(content);
      if (read === undefined) others.push(run.type);
      else if (!struck) text += read.slice(start, end);
    }
    const { formatting } = run;
    if (text !== "")
      runs.push({ text, ...(formatting === undefined ? {} : { formatting }) });
  };
  const read = (items: readonly ParagraphContent[], struck: boolean): void => {
    for (const item of items) {
      if (item.type === "run") readRun(item, struck);
      else if (isInlineContainer(item))
        read(childrenOf(item), struck || isRemovedRevision(item));
      else {
        const start = offset;
        offset += inlineWidth(item);
        if (start < to && offset > from) others.push(item.type);
      }
    }
  };
  read(paragraph.content, false);
  return { runs: joinedRuns(runs), others };
};

const paragraphAt = (
  document: Document,
  { story, blockId }: TextPosition,
): Paragraph | undefined => {
  const body = findStoryBody(document, story);
  return body === undefined
    ? undefined
    : storyParagraphs(body).find(
        ({ paragraph: { paraId } }) =>
          paraId !== undefined && idKey(paraId) === idKey(blockId),
      )?.paragraph;
};

/** The text of runs, without their formatting. */
export const textOf = (runs: readonly ReturningRun[]): string =>
  runs.map(({ text }) => text).join("");

/** The range an operation removes or strikes, with the document before it. */
const removedBy = (op: DocumentOp): Span | undefined => {
  if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE) return op;
  if (op.type !== DOCUMENT_OP_TYPES.REPLACE_INLINE) return undefined;
  const { from, to } = restoredText(op);
  const { story, blockId } = op;
  return {
    from: { story, blockId, offset: from.offset },
    to: { story, blockId, offset: to.offset },
  };
};

/** What of a removed range stands again once every edit that is gone is. */
const standsAgain = (
  document: Document,
  { from, to }: Span,
  gone: readonly Span[],
): string => {
  const paragraph = paragraphAt(document, from);
  if (paragraph === undefined) return "";
  let text = "";
  let offset = from.offset;
  const read = (end: number): void => {
    if (offset < end) text += textOf(runsIn(paragraph, offset, end).runs);
  };
  for (const span of gone
    .filter((piece) => sameParagraph(piece.from, from))
    .toSorted((left, right) => left.from.offset - right.from.offset)) {
    read(Math.min(span.from.offset, to.offset));
    offset = Math.max(offset, span.to.offset);
  }
  read(to.offset);
  return text;
};

/** What an edit that no longer stands leaves behind. */
export type GoneEdit = {
  opId: string;
  /**
   * What still stood of the text it typed, placed in the document showing
   * every edit of the run: a piece for each place a later one parted it at,
   * without what a later one deleted. Empty when it typed anything besides
   * text.
   */
  typed: readonly ReturningText[];
  /** The text it deleted, which stands again. */
  deleted: string;
};

type GoneEditsOptions = {
  /** The document before the run. */
  before: Document;
  /** Pending edits, each made in the document the one before it left. */
  run: readonly PendingEdit[];
  applyBatch: SequencingKernel["applyBatch"];
};

type Piece = Typed & { opId: string };

/** The edits of a run that no longer stand, in the order they were made. */
export const goneEdits = ({
  before,
  run,
  applyBatch,
}: GoneEditsOptions): GoneEdit[] => {
  const after = (document: Document, ops: readonly DocumentOp[]): Document =>
    ops.length === 0
      ? document
      : applyBatch(document, ops).unwrap(
          "A pending edit applies where it was made.",
        ).document;
  let document = before;
  let pieces: Piece[] = [];
  // Edits whose text an operation leaves no place to follow.
  const unread = new Set<string>();
  const deleted = new Map<string, string>();
  for (const edit of run) {
    const { opId, ops } = edit.batch;
    for (const [index, operation] of operationsOf(edit).entries()) {
      const removed = edit.gone
        ? operation.ops.flatMap((op) => removedBy(op) ?? []).at(0)
        : undefined;
      if (removed !== undefined)
        deleted.set(
          opId,
          (deleted.get(opId) ?? "") +
            standsAgain(after(document, ops.slice(0, index)), removed, pieces),
        );
      const crossed: Piece[] = [];
      for (const { from, to, ...piece } of pieces) {
        const spans = spanOver({ from, to }, operation);
        if (spans === undefined) unread.add(piece.opId);
        else for (const span of spans) crossed.push({ ...span, ...piece });
      }
      pieces = crossed;
      if (edit.gone && edit.typed)
        for (const op of operation.ops) {
          const typed = typedBy(op);
          if (typed !== undefined) pieces.push({ ...typed, opId });
          else if (!PUTS_NOTHING_IN.has(op.type)) unread.add(opId);
        }
    }
    document = after(document, ops);
  }
  const texts = new Map<string, ReturningText[]>();
  for (const { opId, from, to, author } of pieces) {
    const paragraph = paragraphAt(document, from);
    const { runs, others } =
      paragraph === undefined
        ? { runs: [], others: [undefined] }
        : runsIn(paragraph, from.offset, to.offset);
    if (others.length > 0) unread.add(opId);
    else if (runs.length > 0)
      texts.set(opId, [
        ...(texts.get(opId) ?? []),
        { at: from, runs, ...(author === undefined ? {} : { author }) },
      ]);
  }
  return run.flatMap(({ batch: { opId }, gone }) =>
    gone
      ? [
          {
            opId,
            typed: unread.has(opId) ? [] : (texts.get(opId) ?? []),
            deleted: deleted.get(opId) ?? "",
          },
        ]
      : [],
  );
};

/** Whether two texts hold the same characters, in any order. */
export const sameCharacters = (left: string, right: string): boolean =>
  left.length === right.length &&
  left.split("").toSorted().join("") === right.split("").toSorted().join("");

/** Whether text can go in at a position of a document. */
export const takesTextAt = (document: Document, at: TextPosition): boolean => {
  const paragraph = paragraphAt(document, at);
  return paragraph !== undefined && at.offset <= paragraphLength(paragraph);
};

/**
 * Texts in the order they stand in a document. Two at one place keep the
 * order they are given in.
 */
export const inDocumentOrder = <Text extends { at: TextPosition }>(
  document: Document,
  texts: readonly Text[],
): Text[] => {
  const places = new Map<string, number>();
  for (const story of documentStories(document)) {
    const body = findStoryBody(document, story);
    if (body === undefined) continue;
    for (const { paragraph } of storyParagraphs(body))
      if (paragraph.paraId !== undefined)
        places.set(idKey(paragraph.paraId), places.size);
  }
  const placeOf = ({ at }: Text): number => places.get(idKey(at.blockId)) ?? 0;
  return texts.toSorted(
    (left, right) =>
      placeOf(left) - placeOf(right) || left.at.offset - right.at.offset,
  );
};
