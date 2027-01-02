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
import { expectParagraphAttrs, expectTextBoxAttrs } from "../prosemirror/attrs";
import { joinedParagraphPosition } from "../prosemirror/commands/paragraphBookmarkJoin";
import { isBlockBoundaryNode } from "../prosemirror/keptRangeBoundaries";
import { paragraphLeftAfter } from "../prosemirror/paragraphPropertyCarry";
import {
  isDeletedPPrMark,
  markGoesWhenAccepted,
  paragraphGoes,
  runInCellPending,
} from "../prosemirror/tableRunIn";
import { textBoxHostParagraph } from "../prosemirror/textBoxHostParagraph";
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
   * Where paragraphs start that an earlier operation in the batch adds live
   * non-text content to (such as a point comment), so a pending join reads
   * them as keeping content (`keepsContent`).
   */
  contentWritten?: ReadonlySet<number> | undefined;
  /**
   * Where paragraphs start whose break an earlier merge in the batch removes,
   * so pending joins read back across them as one at a time does.
   */
  breaksRemoved?: ReadonlySet<number> | undefined;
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
 * Whether accepting keeps content from the paragraph at `paragraphPos`:
 * live words, words written by an earlier operation of the batch, or live
 * non-text content (such as a page break, text box, bookmark, image, or
 * footnote reference mark) that `paragraphGoes(..., "accept")` preserves.
 */
const keepsContent = (options: PendingJoinBoundsOptions): boolean => {
  const paragraph = options.doc.nodeAt(options.paragraphPos);
  if (paragraph?.type.name === "textBox")
    return (
      expectTextBoxAttrs(paragraph)._docxTrackedChange?.type !== "deletion"
    );
  if (paragraph?.type.name !== "paragraph") return false;
  if (options.wordsWritten?.has(options.paragraphPos) === true) return true;
  if (keepsWords(options)) return true;
  // `paragraphGoes` returns false whenever the paragraph's own break stays
  // (`!markGoesWhenAccepted`), even if all of its words are pending deletion.
  // Only check non-text live content when the paragraph's break goes.
  return (
    markGoesWhenAccepted(paragraph.attrs["pPrMark"]) &&
    (options.contentWritten?.has(options.paragraphPos) === true ||
      (paragraph.content.size > 0 && !paragraphGoes(paragraph, "accept")))
  );
};

/**
 * Whether the paragraph at `paragraphPos` holds only deleted content and goes
 * whole on acceptance (`paragraphGoes(..., "accept")`), parting an insertion
 * gap unless live content runs across it.
 */
const goesWholeWithDeletedContent = (
  options: PendingJoinBoundsOptions,
): boolean => {
  const paragraph = options.doc.nodeAt(options.paragraphPos);
  if (paragraph?.type.name !== "paragraph") return false;
  if (options.wordsWritten?.has(options.paragraphPos) === true) return false;
  if (options.contentWritten?.has(options.paragraphPos) === true) return false;
  return paragraph.content.size > 0 && paragraphGoes(paragraph, "accept");
};

/**
 * Whether a join read back from after a paragraph runs on across its mark: a
 * deleted one, or one an insertion added and another author deleted after
 * (`deletion`). A deletion its own author recorded beside the insertion (a
 * whole-paragraph deletion before a table keeps it there) ends the join read
 * back, as an added mark does.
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
): boolean => {
  if (mark == null) return false;
  if (isDeletedPPrMark(mark)) return true;
  return (
    mark.deletion !== undefined &&
    mark.deletion.info.author !== mark.info.author
  );
};

const joinsOnFromBefore = (paragraph: PMNode): boolean =>
  markJoinsOnFromBefore(expectParagraphAttrs(paragraph).pPrMark);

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
  breaksRemoved?: ReadonlySet<number>,
): number | null => {
  const $place = doc.resolve(position);
  let end = position;
  let index = $place.index() - 1;
  while (index >= 0 && isBlockBoundaryNode($place.parent.child(index))) {
    end -= $place.parent.child(index).nodeSize;
    index -= 1;
  }
  const before = blockWithItsTextBoxesBefore(doc.resolve(end));
  if (!before) return null;
  if (before.node.type.name === "textBox") {
    const attrs = expectTextBoxAttrs(before.node);
    if (attrs._docxPlacement !== "standalone") return null;
    // A multi-box standalone group stores `_docxHostParagraph` on its first box.
    let hostNode = before.node;
    let hostPos = before.position;
    if (attrs._docxGroupId !== undefined) {
      const $before = doc.resolve(before.position);
      for (let i = $before.index() - 1; i >= 0; i -= 1) {
        const sibling = $before.parent.child(i);
        if (
          sibling.type.name !== "textBox" ||
          expectTextBoxAttrs(sibling)._docxGroupId !== attrs._docxGroupId
        )
          break;
        hostNode = sibling;
        hostPos -= sibling.nodeSize;
      }
    }
    const host = textBoxHostParagraph(hostNode);
    return host !== undefined && joinsOnFromBefore(host) ? hostPos : null;
  }
  const atPosition = doc.nodeAt(position);
  const removedByBatch =
    breaksRemoved?.has(before.position) === true &&
    atPosition?.type.name === "paragraph" &&
    (joinsOnFromBefore(atPosition) || breaksRemoved.has(position));
  if (
    before.node.type.name !== "paragraph" ||
    (!joinsOnFromBefore(before.node) && !removedByBatch)
  )
    return null;
  if (
    atPosition?.type.name === "paragraph" &&
    !removedByBatch &&
    joinedParagraphPosition(doc, before.position) !== position
  )
    return null;
  return before.position;
};

const incomingJoinIncludes = (
  options: PendingJoinBoundsOptions,
  include: (paragraph: PendingJoinBoundsOptions) => boolean,
): boolean => {
  const { doc, paragraphPos, startsFrom, breaksRemoved } = options;
  for (
    let previous = joinedFromBefore(doc, paragraphPos, breaksRemoved);
    reachesBackTo(previous, startsFrom);
    previous = joinedFromBefore(doc, previous, breaksRemoved)
  )
    if (include({ ...options, paragraphPos: previous })) return true;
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
): boolean =>
  firstJoinParagraphBefore(
    options,
    options.paragraphPos,
    options.paragraphPos,
  ) < options.paragraphPos;

/**
 * The earliest paragraph a pending join reaches back to from `fromPos` (bounded
 * by `startsFrom` and `limitBefore`). A paragraph that still holds deleted words
 * and goes whole (`goesWholeWithDeletedContent`, using `paragraphGoes`) parts
 * the walk: empty paragraphs beyond it do not pull the place across on their
 * own. Once a paragraph that keeps live content (`keepsContent`) is found
 * beyond it, that paragraph moves the place and empty paragraphs directly
 * before it count too.
 */
const firstJoinParagraphBefore = (
  options: PendingJoinBoundsOptions,
  fromPos: number,
  limitBefore: number,
): number => {
  const { doc, startsFrom, breaksRemoved } = options;
  let first = limitBefore;
  let parted = false;
  for (
    let previous = joinedFromBefore(doc, fromPos, breaksRemoved);
    reachesBackTo(previous, startsFrom);
    previous = joinedFromBefore(doc, previous, breaksRemoved)
  ) {
    const candidate = { ...options, paragraphPos: previous };
    const isParagraph = doc.nodeAt(previous)?.type.name === "paragraph";
    if (keepsContent(candidate)) {
      parted = false;
      if (isParagraph && previous < first) first = previous;
    } else if (!goesWholeWithDeletedContent(candidate)) {
      if (!parted && isParagraph && previous < first) first = previous;
    } else {
      parted = true;
    }
  }
  return first;
};

/**
 * Whether a paragraph that holds only deleted content and goes whole
 * (`goesWholeWithDeletedContent`) stands strictly between `fromPos` and `toPos`
 * along the pending join chain.
 */
const partedBetween = (
  options: PendingJoinBoundsOptions,
  fromPos: number,
  toPos: number,
): boolean => {
  const { doc, breaksRemoved } = options;
  for (
    let previous = joinedFromBefore(doc, toPos, breaksRemoved);
    previous !== null && previous > fromPos;
    previous = joinedFromBefore(doc, previous, breaksRemoved)
  ) {
    if (goesWholeWithDeletedContent({ ...options, paragraphPos: previous }))
      return true;
  }
  return false;
};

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
  const first = firstJoinParagraphBefore(
    { doc, paragraphPos: tablePos, noteReferences, wordsWritten },
    tablePos,
    tablePos,
  );
  return first < tablePos ? first : null;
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
 * with no words left (an emptied final carrier, or one going whole) runs
 * nothing together, nor does a paragraph going whole with no join running
 * through it: blocks keep their places. As a batch runs, a paragraph an
 * earlier operation put in the join's way keeps words, so the join runs into
 * it (`endsAt`), and one put before the paragraph starts it again
 * (`startsFrom`).
 */
export const pendingJoinParagraphs = (
  options: PendingJoinBoundsOptions,
): PendingJoinParagraphs => {
  const { doc, paragraphPos, noteReferences, wordsWritten, endsAt } = options;
  const paragraph = doc.nodeAt(paragraphPos);
  let after = paragraphPos;
  // Where the join is read back from: the paragraph it leaves, or the gap
  // where it runs into a paragraph an earlier operation put there.
  let backFrom = paragraphPos;
  const hasLiveContent =
    keepsContent(options) || incomingJoinIncludes(options, keepsContent);
  if (
    paragraph?.type.name === "paragraph" &&
    markGoesWhenAccepted(paragraph.attrs["pPrMark"]) &&
    (hasLiveContent || !goesWholeWithDeletedContent(options))
  ) {
    const survivor = paragraphLeftAfter({ doc, paragraphPos });
    // The join reaches a gap up to the paragraph it leaves, or past it where
    // that one's break goes too, with nothing after it to join.
    const last = survivor ?? paragraphPos;
    const reach = markGoesWhenAccepted(doc.nodeAt(last)?.attrs["pPrMark"])
      ? endOfParagraphWithItsTextBoxes(doc, last)
      : last;
    if (
      endsAt !== undefined &&
      endsAt > paragraphPos &&
      endsAt <= reach &&
      (hasLiveContent || !partedBetween(options, paragraphPos, endsAt))
    ) {
      after = lastParagraphBefore(doc, paragraphPos, endsAt);
      backFrom = endsAt;
    } else if (
      survivor !== null &&
      keepsWords({
        doc,
        paragraphPos: survivor,
        noteReferences,
        wordsWritten,
      }) &&
      (hasLiveContent || !partedBetween(options, paragraphPos, survivor))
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
    (backFrom !== paragraphPos || keepsContent(options))
  ) {
    before = firstJoinParagraphBefore(options, backFrom, before);
  }
  return { first: before, last: after };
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
   * with the one its join leaves (`pendingJoinParagraphs`).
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
    return last === paragraphPos
      ? { type: "afterParagraph" }
      : { type: "afterJoin", survivor: last, keepsWords: false };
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
  return {
    before: first,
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
