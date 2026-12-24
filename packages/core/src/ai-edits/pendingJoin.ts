/**
 * How a pending join reads: the paragraphs whose breaks are pending removal
 * run into the paragraph the join leaves once accepted. Both engines place a
 * block beside such a paragraph by this reading, the default one as its batch
 * runs and the canonical session against the document its batch read.
 */

import type { Node as PMNode } from "prosemirror-model";

import type { FolioDocumentOperation } from "../document-operations";
import {
  blockWithItsTextBoxesBefore,
  endOfParagraphWithItsTextBoxes,
} from "../prosemirror/anchoredTextBoxes";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import { joinedParagraphPosition } from "../prosemirror/commands/paragraphBookmarkJoin";
import { isBlockBoundaryNode } from "../prosemirror/keptRangeBoundaries";
import { paragraphLeftAfter } from "../prosemirror/paragraphPropertyCarry";
import {
  holdsOnlyInsertedContent,
  isDeletedPPrMark,
  markGoesWhenAccepted,
  paragraphGoes,
  runInCellPending,
} from "../prosemirror/tableRunIn";
import { isZeroWidthAnchor } from "../prosemirror/zeroWidthAnchors";
import { buildCleanBlockText } from "./clean-text";
import type { NoteReferenceLabels } from "./note-references";
import type { FolioAIEditSkippedOperation } from "./types";

/** A table row's or cell's revision record. */
const hasRevisionMarker = (value: unknown): boolean =>
  typeof value === "object" && value !== null && "revisionId" in value;

/** Whether a table cell is pending deletion. */
const isDeletedCell = (cell: PMNode): boolean => {
  const marker: unknown = cell.attrs["cellMarker"];
  return (
    typeof marker === "object" &&
    marker !== null &&
    "kind" in marker &&
    marker.kind === "del"
  );
};

/**
 * Whether accepting every change removes the paragraph at `blockFrom` whole:
 * its paragraph mark and all of its text pending deletion (`cleanText`, the
 * accepted reading, is empty), or the table row or cell holding it pending
 * deletion. A reader lists such a paragraph as a blank block.
 *
 * Word keeps a paragraph whose mark is deleted joined to the next one: text
 * typed into it stays inserted there, and accepting runs it into the next
 * paragraph (or, in a deleted row, takes it away with the row). An operation
 * that asks for the paragraph to read something cannot get that without
 * rejecting the deletion, which is the reviewer's call, not a side effect.
 */
export const isPendingDeletion = (
  doc: PMNode,
  blockFrom: number,
  paragraph: PMNode,
  cleanText: string,
): boolean => {
  if (
    cleanText.length === 0 &&
    markGoesWhenAccepted(paragraph.attrs["pPrMark"])
  ) {
    return true;
  }
  return inDeletedTablePart(doc, blockFrom);
};

/**
 * Whether a table row or cell holding the position `blockFrom` is pending
 * deletion, so accepting takes away everything in it, a paragraph put there
 * included.
 */
export const inDeletedTablePart = (doc: PMNode, blockFrom: number): boolean => {
  const $block = doc.resolve(blockFrom);
  for (let depth = $block.depth; depth > 0; depth -= 1) {
    const ancestor = $block.node(depth);
    const name = ancestor.type.name;
    if (name === "tableRow" && hasRevisionMarker(ancestor.attrs["trDel"])) {
      return true;
    }
    if (
      (name === "tableCell" || name === "tableHeader") &&
      isDeletedCell(ancestor)
    ) {
      return true;
    }
  }
  return false;
};

export type PendingJoinBoundsOptions = {
  doc: PMNode;
  paragraphPos: number;
  noteReferences: NoteReferenceLabels;
  /**
   * Where paragraphs start that a batch's earlier operations write words
   * into (a merge's separator): as the batch runs they keep words, so a join
   * runs them into the paragraph it leaves.
   */
  wordsWritten?: ReadonlySet<number> | undefined;
  /**
   * The nearest gap before the paragraph where a batch's earlier operations
   * put one: as the batch runs it takes the words before it, so no join
   * reaches back across it.
   */
  startsFrom?: number | undefined;
  /**
   * The nearest gap after the paragraph where a batch's earlier operations
   * put one: as the batch runs that one keeps words, so a join from the
   * paragraph that reaches the gap runs into it there.
   */
  endsAt?: number | undefined;
};

/** The last paragraph from `paragraphPos` on that ends before `gap`. */
const lastParagraphBefore = (
  doc: PMNode,
  paragraphPos: number,
  gap: number,
): number => {
  const at = doc.resolve(paragraphPos);
  let last = paragraphPos;
  let position = paragraphPos;
  for (let index = at.index(); index < at.parent.childCount; index++) {
    const block = at.parent.child(index);
    if (position + block.nodeSize > gap) break;
    if (block.type.name === "paragraph") last = position;
    position += block.nodeSize;
  }
  return last;
};

/** Whether the join read back from a paragraph reaches `previous`. */
const reachesBackTo = (
  previous: number | null,
  startsFrom: number | undefined,
): previous is number =>
  previous !== null && (startsFrom === undefined || previous >= startsFrom);

const keepsWords = ({
  doc,
  paragraphPos,
  noteReferences,
  wordsWritten,
}: PendingJoinBoundsOptions): boolean => {
  const paragraph = doc.nodeAt(paragraphPos);
  if (paragraph?.type.name !== "paragraph") return false;
  if (wordsWritten?.has(paragraphPos) === true) return true;
  const cleanText = buildCleanBlockText(paragraph, paragraphPos, {
    fieldResults: "text",
    noteReferences,
  }).text;
  return (
    cleanText.length > 0 &&
    !isPendingDeletion(doc, paragraphPos, paragraph, cleanText)
  );
};

/**
 * Whether accepting runs the paragraph into the one its pending join leaves:
 * it keeps words, or it is empty. One whose words are all pending deletion
 * goes whole instead.
 */
const joinsIn = (options: PendingJoinBoundsOptions): boolean =>
  options.doc.nodeAt(options.paragraphPos)?.content.size === 0 ||
  keepsWords(options);

/**
 * Whether a join read back from after a paragraph runs on across its mark: a
 * deleted one, or an added one deleted after (`deletion`). Before a table, a
 * deletion its own author recorded beside the insertion (a whole-paragraph
 * deletion keeps it there) ends the join read back, as an added mark does.
 */
export const markJoinsOnFromBefore = (
  mark:
    | {
        readonly info: { readonly author: string };
        readonly deletion?:
          { readonly info: { readonly author: string } } | undefined;
      }
    | null
    | undefined,
  into: "paragraph" | "table",
): boolean => {
  if (mark == null) return false;
  if (isDeletedPPrMark(mark)) return true;
  return (
    mark.deletion !== undefined &&
    (into === "paragraph" || mark.deletion.info.author !== mark.info.author)
  );
};

/**
 * The paragraph whose break, once gone, runs it into `position`, the start of
 * a paragraph or a place between blocks: the paragraph before it, past its text
 * boxes and the typed range boundaries between them, when its break is
 * pending removal. Into a paragraph, the two must join as
 * `joinedParagraphPosition` reads it, the rule `paragraphLeftAfter` follows
 * forward, so a join reads the same in either direction. Null when nothing runs into `position`.
 */
export const joinedFromBefore = (
  doc: PMNode,
  position: number,
): number | null => {
  const $place = doc.resolve(position);
  let end = position;
  let index = $place.index() - 1;
  while (index >= 0 && isBlockBoundaryNode($place.parent.child(index))) {
    end -= $place.parent.child(index).nodeSize;
    index -= 1;
  }
  const before = blockWithItsTextBoxesBefore(doc.resolve(end));
  if (
    before?.node.type.name !== "paragraph" ||
    !markJoinsOnFromBefore(
      expectParagraphAttrs(before.node).pPrMark,
      doc.nodeAt(position)?.type.spec["tableRole"] === "table"
        ? "table"
        : "paragraph",
    )
  )
    return null;
  if (
    doc.nodeAt(position)?.type.name === "paragraph" &&
    joinedParagraphPosition(doc, before.position) !== position
  )
    return null;
  return before.position;
};

const incomingJoinIncludes = (
  {
    doc,
    paragraphPos,
    noteReferences,
    wordsWritten,
    startsFrom,
  }: PendingJoinBoundsOptions,
  include: (paragraph: PendingJoinBoundsOptions) => boolean,
): boolean => {
  for (
    let previous = joinedFromBefore(doc, paragraphPos);
    reachesBackTo(previous, startsFrom);
    previous = joinedFromBefore(doc, previous)
  )
    if (include({ doc, paragraphPos: previous, noteReferences, wordsWritten }))
      return true;
  return false;
};

/**
 * Whether a pending join runs earlier words on to `paragraphPos`, the start of
 * a paragraph or a place between blocks: the paragraphs before it, back to one
 * that keeps words, all have their breaks pending removal.
 */
export const joinRunsWordsInto = (options: PendingJoinBoundsOptions): boolean =>
  incomingJoinIncludes(options, keepsWords);

/** Empty paragraphs join too. Paragraphs taken whole leave no join to order against. */
export const joinRunsParagraphsInto = (
  options: PendingJoinBoundsOptions,
): boolean => incomingJoinIncludes(options, joinsIn);

/**
 * The first paragraph a pending join runs into the table at `tablePos`, its
 * words joining the table's first cell once accepted, or null when no join
 * runs words into it or the cell they would join is itself pending. A block
 * put before the table goes before this paragraph, as one put before any
 * paragraph of a join goes before its first (`pendingJoinParagraphs`): in
 * the gap between the join and the table it would take the joined words.
 */
export const firstParagraphJoiningTable = ({
  doc,
  paragraphPos: tablePos,
  noteReferences,
  wordsWritten,
}: PendingJoinBoundsOptions): number | null => {
  const table = doc.nodeAt(tablePos);
  if (
    table?.type.spec["tableRole"] !== "table" ||
    runInCellPending(table) ||
    !joinRunsWordsInto({
      doc,
      paragraphPos: tablePos,
      noteReferences,
      wordsWritten,
    })
  )
    return null;
  let first: number | null = null;
  for (
    let previous = joinedFromBefore(doc, tablePos);
    previous !== null;
    previous = joinedFromBefore(doc, previous)
  )
    if (joinsIn({ doc, paragraphPos: previous, noteReferences, wordsWritten }))
      first = previous;
  return first;
};

/** The first and the last paragraph of a pending join, by node position. */
export type PendingJoinParagraphs = { first: number; last: number };

/**
 * The paragraphs a pending join makes one of with the paragraph at
 * `paragraphPos`, read as accepting every change leaves them: a block put
 * before it goes before `first`, and one put after it goes after `last`. A
 * join runs the words of each paragraph whose break is pending removal into
 * the paragraph it leaves, so a block put between them would take those
 * words once accepted, as the same edits applied directly never do. Where a
 * paragraph runs into one the join leaves that keeps words of its own, a
 * block after any paragraph of the join goes after the paragraph it leaves,
 * and a block before any of them goes before the first paragraph the join
 * takes in, empty ones included. Both directions cross the typed range
 * boundaries a join crosses (`joinedFromBefore`). A join into a paragraph
 * with no words left (an emptied final carrier, or one going whole) leaves
 * no words on both sides (`insertionBeforeWordlessJoin` places a block put
 * before it), nor does a paragraph going whole with no join running through
 * it: blocks keep their places. As a batch runs, a paragraph an
 * earlier operation put in the join's way keeps words, so the join runs into
 * it (`endsAt`), and one put before the paragraph starts it again
 * (`startsFrom`).
 */
export const pendingJoinParagraphs = (
  options: PendingJoinBoundsOptions,
): PendingJoinParagraphs => {
  const {
    doc,
    paragraphPos,
    noteReferences,
    wordsWritten,
    startsFrom,
    endsAt,
  } = options;
  const paragraph = doc.nodeAt(paragraphPos);
  let after = paragraphPos;
  // Where the join is read back from: the paragraph it leaves, or the gap
  // where it runs into a paragraph an earlier operation put there.
  let backFrom = paragraphPos;
  if (
    paragraph?.type.name === "paragraph" &&
    markGoesWhenAccepted(paragraph.attrs["pPrMark"]) &&
    (joinsIn(options) || joinRunsWordsInto(options))
  ) {
    const survivor = paragraphLeftAfter({ doc, paragraphPos });
    // The join reaches a gap up to the paragraph it leaves, or past it where
    // that one's break goes too, with nothing after it to join.
    const last = survivor ?? paragraphPos;
    const reach = markGoesWhenAccepted(doc.nodeAt(last)?.attrs["pPrMark"])
      ? endOfParagraphWithItsTextBoxes(doc, last)
      : last;
    if (endsAt !== undefined && endsAt > paragraphPos && endsAt <= reach) {
      after = lastParagraphBefore(doc, paragraphPos, endsAt);
      backFrom = endsAt;
    } else if (
      survivor !== null &&
      keepsWords({ doc, paragraphPos: survivor, noteReferences, wordsWritten })
    ) {
      after = survivor;
      backFrom = survivor;
    }
  }
  // Back from the paragraph the join leaves, so every paragraph of the join
  // reads the same first one, whichever of them the block is put beside.
  let before = paragraphPos;
  if (
    paragraph?.type.name === "paragraph" &&
    (backFrom !== paragraphPos || keepsWords(options))
  ) {
    for (
      let previous = joinedFromBefore(doc, backFrom);
      reachesBackTo(previous, startsFrom);
      previous = joinedFromBefore(doc, previous)
    )
      if (
        previous < before &&
        joinsIn({ doc, paragraphPos: previous, noteReferences, wordsWritten })
      )
        before = previous;
  }
  return { first: before, last: after };
};

/**
 * Where a container's last paragraph was deleted, taking the break before it
 * and leaving its own mark, the words before it run into that wordless mark:
 * a block put after one of the paragraphs in the join goes after the mark, as
 * they read as one paragraph. `survivor` is the paragraph holding it and `lastInserted` the last of
 * the paragraphs already inserted after it, the survivor where none is. Null
 * for a paragraph no such join runs through, and where anything else follows
 * the mark: an emptied paragraph amid others keeps its place.
 */
const joinIntoDeletedLast = (
  options: PendingJoinBoundsOptions,
): { survivor: number; lastInserted: number } | null => {
  const { doc, paragraphPos } = options;
  const paragraph = doc.nodeAt(paragraphPos);
  if (
    paragraph?.type.name !== "paragraph" ||
    keepsWords(options) ||
    !joinRunsWordsInto(options)
  )
    return null;
  const survivor = markGoesWhenAccepted(paragraph.attrs["pPrMark"])
    ? paragraphLeftAfter({ doc, paragraphPos })
    : paragraphPos;
  if (survivor === null || keepsWords({ ...options, paragraphPos: survivor }))
    return null;
  let lastInserted = survivor;
  for (;;) {
    const next = endOfParagraphWithItsTextBoxes(doc, lastInserted);
    const node = doc.nodeAt(next);
    if (node === null) return { survivor, lastInserted };
    if (!holdsOnlyInsertedContent(node)) return null;
    lastInserted = next;
  }
};

/**
 * The paragraph a block put before the one at `paragraphPos` goes after, where
 * the words before it run into a deleted last paragraph
 * (`joinIntoDeletedLast`): past the paragraphs already inserted there, so
 * blocks put before one paragraph, one call after another, stand in the order
 * they came. Null where the block goes before its paragraph or its join.
 */
const insertionBeforeWordlessJoin = (
  options: PendingJoinBoundsOptions,
): number | null => joinIntoDeletedLast(options)?.lastInserted ?? null;

/**
 * The paragraph whose words a pending join runs through the one at
 * `paragraphPos` into a mark that keeps none, as deleting a container's last
 * paragraph leaves it. A block put among those paragraphs goes right after
 * this one and takes over its deleted break, so accepting runs no words into
 * the block. `survivor` is the paragraph holding that mark. Null where no such
 * join runs through, or where a paragraph after this place in the join keeps
 * words.
 */
export const wordsJoinedIntoNone = (
  options: PendingJoinBoundsOptions,
): { words: number; survivor: number } | null => {
  const { doc, paragraphPos } = options;
  const paragraph = doc.nodeAt(paragraphPos);
  if (paragraph?.type.name !== "paragraph" || keepsWords(options)) return null;
  const survivor = markGoesWhenAccepted(paragraph.attrs["pPrMark"])
    ? paragraphLeftAfter({ doc, paragraphPos })
    : paragraphPos;
  if (survivor === null || keepsWords({ ...options, paragraphPos: survivor }))
    return null;
  // Read back from the mark: the last words before it are what runs into it.
  let words: number | null = null;
  for (
    let previous = joinedFromBefore(doc, survivor);
    previous !== null && words === null;
    previous = joinedFromBefore(doc, previous)
  )
    if (keepsWords({ ...options, paragraphPos: previous })) words = previous;
  return words !== null && words < paragraphPos ? { words, survivor } : null;
};

/** Where a paragraph put after one whose break is pending removal goes. */
export type PendingBreakInsertion =
  /**
   * Right after that paragraph, with its properties: both it and the
   * paragraph its join leaves keep words once accepted, and accepting runs
   * its words into the new paragraph while the other stays its own, as a
   * paragraph typed at its end records it.
   */
  | { type: "afterParagraph" }
  /**
   * After `survivor`, the paragraph the join leaves, with that one's
   * properties, so accepting leaves one paragraph there and the new one
   * after it, as the same edits applied directly do: the paragraph keeps
   * words but the one its join leaves keeps none (a last-paragraph deletion
   * took it over), or the paragraph keeps none and reads as one paragraph
   * with the one its join leaves (`pendingJoinParagraphs`,
   * `joinIntoDeletedLast`).
   */
  | {
      type: "afterJoin";
      survivor: number;
      /** Whether the paragraph itself keeps words. */
      keepsWords: boolean;
    };

/**
 * The place of a paragraph put after the paragraph at `paragraphPos`
 * (`PendingBreakInsertion`). A paragraph whose break stays takes it right
 * after itself.
 */
export const insertionAfterPendingBreak = (
  options: PendingJoinBoundsOptions,
): PendingBreakInsertion => {
  const { doc, paragraphPos, noteReferences, wordsWritten } = options;
  if (!markGoesWhenAccepted(doc.nodeAt(paragraphPos)?.attrs["pPrMark"]))
    return { type: "afterParagraph" };
  if (!keepsWords(options)) {
    const { last } = pendingJoinParagraphs(options);
    const survivor =
      last === paragraphPos
        ? (joinIntoDeletedLast(options)?.survivor ?? null)
        : last;
    return survivor === null
      ? { type: "afterParagraph" }
      : { type: "afterJoin", survivor, keepsWords: false };
  }
  const survivor = paragraphLeftAfter({ doc, paragraphPos });
  return survivor === null ||
    keepsWords({ doc, paragraphPos: survivor, noteReferences, wordsWritten })
    ? { type: "afterParagraph" }
    : { type: "afterJoin", survivor, keepsWords: true };
};

/**
 * Where a block goes before and after the paragraph at `paragraphPos`, read
 * as the joined paragraph a pending join makes of it (`pendingJoinParagraphs`):
 * before the first paragraph of the join, and after the last one with the
 * text boxes drawn in it.
 */
export const pendingJoinBounds = (
  options: PendingJoinBoundsOptions,
): { before: number; after: number } => {
  const { first, last } = pendingJoinParagraphs(options);
  const past = insertionBeforeWordlessJoin(options);
  return {
    before:
      past === null ? first : endOfParagraphWithItsTextBoxes(options.doc, past),
    after: endOfParagraphWithItsTextBoxes(options.doc, last),
  };
};

/** A refusal both engines give beside a pending paragraph mark deletion. */
export type PendingRefusal = Omit<FolioAIEditSkippedOperation, "id">;

/** An insertion a pending join would run into the words before it or a table after it. */
export const PENDING_JOIN_INSERTION_REFUSAL: PendingRefusal = {
  reason: "pendingParagraphMarkDeletion",
  message:
    "Accepting the pending paragraph mark deletion before this place would run the paragraph together with the words before it or the table after it. Resolve that change first, or insert elsewhere.",
};

/**
 * A table placed right after a paragraph whose break is pending deletion (a
 * join, or a deletion of the paragraph after it that retires that break):
 * accepting the deletion would run the paragraph's words into the table's
 * first cell, which no direct edit does. Refused, as a join into a pending
 * inserted table is.
 */
export const PENDING_BREAK_TABLE_REFUSAL: PendingRefusal = {
  reason: "pendingParagraphMarkDeletion",
  message:
    "Accepting the pending deletion of this paragraph's break would run its words into the inserted table. Resolve that change first, or insert the table elsewhere.",
};

/**
 * A public operation that edits a paragraph's properties waits while the
 * paragraph's mark is pending deletion, in both engines: accepting the
 * deletion gives the joined paragraph the next paragraph's properties, so
 * the edit would not survive it. A merge carries its own result's properties
 * (`mergedParagraphProperties`). The refusal is the rule, not a gap.
 */
export const PENDING_PARAGRAPH_MARK_PROPERTY_REFUSAL: PendingRefusal = {
  reason: "pendingParagraphMarkDeletion",
  message:
    "Resolve the pending paragraph mark deletion before editing its properties, or provide mergedParagraphProperties on the merge operation for atomic intent.",
};

/** Whether every inline the paragraph holds, anchors aside, is pending deletion. */
export const holdsOnlyDeletedContent = (paragraph: PMNode): boolean => {
  let whollyDeleted = true;
  paragraph.descendants((node) => {
    if (!whollyDeleted) {
      return false;
    }
    if (!node.isInline || isZeroWidthAnchor(node)) {
      return true;
    }
    whollyDeleted = node.marks.some((mark) => mark.type.name === "deletion");
    return false;
  });
  return whollyDeleted;
};

/**
 * How accepting a join that reaches a table through a paragraph going whole
 * ends: the legacy engine keeps the incoming paragraph's break at that
 * paragraph, so its words stop before the table; the canonical engine runs
 * them on into the table's first cell.
 */
export type JoinBeforeTable = "stopsAtDeletedParagraph" | "runsIntoFirstCell";

type PendingJoinInsertionOptions = PendingJoinBoundsOptions &
  (
    | { insertedBlock: "paragraph" }
    | { insertedBlock: "table"; joinBeforeTable: JoinBeforeTable }
  );
/**
 * Whether the join a pending mark deletion makes stops at a table after the
 * paragraph, so a block placed there would run into it.
 */
export const joinStopsAtTableAfter = (
  options: PendingJoinInsertionOptions,
): boolean => {
  if (!joinRunsWordsInto(options)) return false;
  const $place = options.doc.resolve(options.paragraphPos);
  const before = blockWithItsTextBoxesBefore($place)?.node ?? null;
  // A deleted paragraph stood at the end of this join: on the legacy engine
  // accepting its removal keeps the incoming paragraph's break, so its words
  // stop here. An inserted paragraph instead extends the join past that
  // stopping mark. On the canonical engine the words run on past it.
  if (
    options.insertedBlock === "table" &&
    options.joinBeforeTable === "stopsAtDeletedParagraph" &&
    before !== null &&
    paragraphGoes(before, "accept")
  )
    return false;
  for (let index = $place.index(); index < $place.parent.childCount; index++) {
    const next = $place.parent.child(index);
    if (next.type.name === "paragraph") return false;
    if (next.type.spec["tableRole"] === "table") {
      return (
        !runInCellPending(next) ||
        (before !== null && holdsOnlyDeletedContent(before))
      );
    }
  }
  return false;
};

/** A paragraph that goes whole once its pending deletions are accepted. */
export const PENDING_WHOLE_PARAGRAPH_REFUSAL: PendingRefusal = {
  reason: "pendingDeletion",
};

/** What an operation that places no block asks of the paragraph it names. */
export type PendingMarkEdit = "paragraphProperties" | "wholeText" | "inline";

/** What an operation of this type asks of the paragraph it names. */
export const pendingMarkEditOf = (
  type: FolioDocumentOperation["type"],
): PendingMarkEdit => {
  if (type === "setBlockParagraphProperties") return "paragraphProperties";
  if (type === "replaceBlock") return "wholeText";
  return "inline";
};

export type PendingMarkEditOptions = {
  edit: PendingMarkEdit;
  doc: PMNode;
  paragraphPos: number;
  paragraph: PMNode;
  /** The paragraph's accepted reading. */
  cleanText: string;
};

/**
 * The shared property boundary, independent of the paragraph's
 * representation: any mark accepting removes, including one added and then
 * deleted by another author, takes the edited properties with it.
 */
export const pendingParagraphPropertiesRefusal = (
  mark: unknown,
): PendingRefusal | undefined =>
  markGoesWhenAccepted(mark)
    ? PENDING_PARAGRAPH_MARK_PROPERTY_REFUSAL
    : undefined;

/**
 * The refusal an operation that places no block meets on a paragraph whose
 * mark is pending deletion, by the rules the default engine applies: its
 * properties wait for the change to be resolved, and so does a replacement of
 * a paragraph that goes whole; inline edits apply.
 */
export const pendingMarkEditRefusal = ({
  edit,
  doc,
  paragraphPos,
  paragraph,
  cleanText,
}: PendingMarkEditOptions): PendingRefusal | undefined => {
  if (edit === "paragraphProperties")
    return pendingParagraphPropertiesRefusal(paragraph.attrs["pPrMark"]);
  if (
    edit === "wholeText" &&
    isPendingDeletion(doc, paragraphPos, paragraph, cleanText)
  )
    return PENDING_WHOLE_PARAGRAPH_REFUSAL;
  return undefined;
};
