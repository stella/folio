/**
 * The instruction of a field that opens in one paragraph and reaches its
 * result in a later one (ECMA-376 §17.16.18). What stands between `begin` and
 * `separate` is code, not content: text put there is gone on the next open.
 *
 * Asked where an edit is made, before an operation exists. Applying an
 * operation never asks, so a sequenced edit gives every version of a room the
 * same document and a stored history replays.
 */
import type { BlockContent, Paragraph } from "@stll/docx-core/model";
import {
  defaultInsertionGap,
  documentStories,
  type EditorIntent,
  findStoryBody,
  inlineLeafSpans,
  locateParagraphThroughTextBoxes,
  type OpStory,
  type TextPosition,
} from "@stll/docx-core/ops";

import type { Document } from "../types/document";
import {
  type CanonicalAdmission,
  contentControlLocksHold,
} from "./canonicalLockGuard";

type FieldMark = "begin" | "separate" | "end";

/** What a story shows, in order, with the marks of fields kept as markup. */
type Piece =
  | { type: "mark"; mark: FieldMark }
  | { type: "paragraph"; id: string | undefined }
  | { type: "shown"; length: number };

const FIELD_MARK =
  /<(?:[\w.-]+:)?fldChar\b[^>]*?\bfldCharType\s*=\s*["'](begin|separate|end)["']/gu;

const isFieldMark = (value: string | undefined): value is FieldMark =>
  value === "begin" || value === "separate" || value === "end";

const marksIn = (xml: string): FieldMark[] =>
  xml.includes("fldChar")
    ? [...xml.matchAll(FIELD_MARK)].flatMap(([, mark]) =>
        isFieldMark(mark) ? [mark] : [],
      )
    : [];

type InlineLeaf = ReturnType<typeof inlineLeafSpans>[number]["node"];

const marksOfLeaf = (leaf: InlineLeaf): FieldMark[] => {
  switch (leaf.type) {
    case "fieldChar":
      return [leaf.charType];
    case "preservedInline":
    case "preservedXml":
      return marksIn(leaf.xml);
    default:
      return [];
  }
};

const paragraphPieces = (paragraph: Paragraph, into: Piece[]): void => {
  into.push({ type: "paragraph", id: paragraph.paraId });
  for (const { node, before, after } of inlineLeafSpans(paragraph.content)) {
    for (const mark of marksOfLeaf(node)) into.push({ type: "mark", mark });
    const length = after.offset - before.offset;
    if (length > 0) into.push({ type: "shown", length });
  }
};

const blockPieces = (block: BlockContent, into: Piece[]): void => {
  switch (block.type) {
    case "paragraph":
      paragraphPieces(block, into);
      return;
    case "table":
      into.push({ type: "shown", length: 1 });
      for (const row of block.rows)
        for (const cell of row.cells)
          for (const child of cell.content) blockPieces(child, into);
      return;
    case "blockSdt":
    case "blockCustomXml":
      for (const child of block.content) blockPieces(child, into);
      return;
    default:
  }
};

type BlockRead = { pieces: readonly Piece[]; hasMarks: boolean };

// An operation leaves every block it does not name the same object, so typing
// reads the one block it edits.
const blockReads = new WeakMap<object, BlockRead>();
const readBlock = (block: BlockContent): BlockRead => {
  let read = blockReads.get(block);
  if (read === undefined) {
    const pieces: Piece[] = [];
    blockPieces(block, pieces);
    read = { pieces, hasMarks: pieces.some(({ type }) => type === "mark") };
    blockReads.set(block, read);
  }
  return read;
};

const holdsMarks = (blocks: readonly BlockContent[]): boolean =>
  blocks.some((block) => readBlock(block).hasMarks);

type Total = { paragraphs: number; shown: number };

/** One instruction reaching over a paragraph's end, and what stands in it. */
type Instruction = Total & {
  firstBlockId: string | undefined;
  lastBlockId: string | undefined;
};

/**
 * The story's instructions that hold a paragraph's start or something shown.
 * A field nothing closes hides nothing, or one stray `begin` would close the
 * rest of the document to edits.
 */
const instructionsIn = (blocks: readonly BlockContent[]): Instruction[] => {
  if (!holdsMarks(blocks)) return [];
  type Open = { at: Total; block: string | undefined; inCode: boolean };
  const open: Open[] = [];
  const total: Total = { paragraphs: 0, shown: 0 };
  let paragraph: string | undefined;
  // Outermost first: an instruction inside another counts once.
  const closed: (Instruction & { start: Total })[] = [];
  const close = (field: Open) => {
    field.inCode = false;
    const { at } = field;
    while (true) {
      const inner = closed.at(-1);
      if (
        inner === undefined ||
        inner.start.paragraphs < at.paragraphs ||
        inner.start.shown < at.shown
      )
        break;
      closed.pop();
    }
    closed.push({
      start: at,
      paragraphs: total.paragraphs - at.paragraphs,
      shown: total.shown - at.shown,
      firstBlockId: field.block,
      lastBlockId: paragraph,
    });
  };
  for (const block of blocks)
    for (const piece of readBlock(block).pieces) {
      if (piece.type === "paragraph") {
        paragraph = piece.id;
        total.paragraphs += 1;
        continue;
      }
      if (piece.type === "shown") {
        total.shown += piece.length;
        continue;
      }
      if (piece.mark === "begin") {
        open.push({ at: { ...total }, block: paragraph, inCode: true });
        continue;
      }
      const field = piece.mark === "end" ? open.pop() : open.at(-1);
      if (field?.inCode === true) close(field);
    }
  return closed.filter(({ paragraphs, shown }) => paragraphs + shown > 0);
};

const totalOf = (instructions: readonly Instruction[]): Total => ({
  paragraphs: instructions.reduce((sum, each) => sum + each.paragraphs, 0),
  shown: instructions.reduce((sum, each) => sum + each.shown, 0),
});

const marksOf = (blocks: readonly BlockContent[]): string =>
  blocks
    .flatMap((block) => readBlock(block).pieces)
    .flatMap((piece) => (piece.type === "mark" ? [piece.mark] : []))
    .join(" ");

const shownIn = (blocks: readonly BlockContent[]): Total => {
  const total: Total = { paragraphs: 0, shown: 0 };
  for (const block of blocks)
    for (const piece of readBlock(block).pieces) {
      if (piece.type === "paragraph") total.paragraphs += 1;
      else if (piece.type === "shown") total.shown += piece.length;
    }
  return total;
};

/**
 * Whether a change that left more inside instructions put it there. One that
 * only took a field's `separate` away left there what already stood behind it.
 */
const addsContent = (
  was: readonly BlockContent[],
  now: readonly BlockContent[],
): boolean => {
  if (marksOf(was) === marksOf(now)) return true;
  const earlier = shownIn(was);
  const total = shownIn(now);
  return total.shown > earlier.shown || total.paragraphs > earlier.paragraphs;
};

export type InstructionViolation = Pick<
  Instruction,
  "firstBlockId" | "lastBlockId"
>;

export const instructionViolationMessage = ({
  firstBlockId = "",
  lastBlockId = "",
}: InstructionViolation): string =>
  `The place is inside the instruction of a field that runs from paragraph ${firstBlockId} to paragraph ${lastBlockId}, which shows no text. Insert before ${firstBlockId} or after ${lastBlockId}.`;

type InstructionViolationOptions = {
  before: Document;
  after: Document;
  admission: CanonicalAdmission;
};

/**
 * The field whose instruction a change from `before` to `after` puts text, a
 * table or a paragraph into, judged on the result as the locks are, so
 * typing, a paste and a batch meet one rule. Undoing, restaging and comparing
 * put back or report what a document already held, and are not judged.
 */
export const instructionViolationBetween = ({
  before,
  after,
  admission,
}: InstructionViolationOptions): InstructionViolation | null => {
  if (!contentControlLocksHold(admission) || before === after) return null;
  for (const story of documentStories(after)) {
    const now = findStoryBody(after, story)?.content;
    const was = findStoryBody(before, story)?.content;
    if (now === undefined || was === undefined || now === was) continue;
    const instructions = instructionsIn(now);
    if (instructions.length === 0) continue;
    const earlier = instructionsIn(was);
    const held = totalOf(earlier);
    const holds = totalOf(instructions);
    if (holds.shown <= held.shown && holds.paragraphs <= held.paragraphs)
      continue;
    if (!addsContent(was, now)) continue;
    const grown = instructions.find((each, index) => {
      const same = earlier.at(index);
      return (
        same === undefined ||
        each.shown > same.shown ||
        each.paragraphs > same.paragraphs
      );
    });
    const { firstBlockId, lastBlockId } = grown ?? instructions[0] ?? {};
    return { firstBlockId, lastBlockId };
  }
  return null;
};

/** The gap before the field a paragraph opens and does not bring to its result. */
const gapBeforeOpenField = (paragraph: Paragraph) => {
  const open: { offset: number; zeroWidthBefore: number }[] = [];
  const inCode: boolean[] = [];
  for (const { node, before } of inlineLeafSpans(paragraph.content))
    for (const mark of marksOfLeaf(node)) {
      if (mark === "begin") {
        open.push(before);
        inCode.push(true);
      } else if (mark === "separate") {
        if (inCode.length > 0) inCode[inCode.length - 1] = false;
      } else {
        open.pop();
        inCode.pop();
      }
    }
  return open.find((_, index) => inCode[index]);
};

const paragraphAt = (
  document: Document,
  story: OpStory,
  blockId: string,
): Paragraph | undefined => {
  const body = findStoryBody(document, story);
  if (body === undefined || !holdsMarks(body.content)) return undefined;
  return locateParagraphThroughTextBoxes(document, story, blockId)?.paragraph;
};

/** `position`, before the field its paragraph opens when it stands past it. */
const outsideField = (
  document: Document,
  position: TextPosition,
): TextPosition => {
  const paragraph = paragraphAt(document, position.story, position.blockId);
  if (paragraph === undefined) return position;
  const field = gapBeforeOpenField(paragraph);
  if (field?.offset !== position.offset) return position;
  const zeroWidthBefore =
    position.zeroWidthBefore ??
    defaultInsertionGap(paragraph.content, position.offset).zeroWidthBefore;
  return zeroWidthBefore <= field.zeroWidthBefore
    ? position
    : { ...position, zeroWidthBefore: field.zeroWidthBefore };
};

const isCaret = (from: TextPosition, to: TextPosition): boolean =>
  from.offset === to.offset && from.blockId === to.blockId;

/**
 * An intent that adds at a caret, moved before a field its paragraph opens
 * there: the visible end of the paragraph is on both sides of the field's
 * code, and only the side before it shows what is added.
 */
export const outsideFieldInstruction = <Intent extends EditorIntent>(
  document: Document,
  intent: Intent,
): Intent => {
  switch (intent.type) {
    case "replaceText":
    case "insertAtom":
    case "replaceFragment":
    case "pasteBlocks": {
      if (!isCaret(intent.from, intent.to)) return intent;
      const at = outsideField(document, intent.from);
      return at === intent.from ? intent : { ...intent, from: at, to: at };
    }
    case "moveFragment":
    case "moveBlocks": {
      const target = outsideField(document, intent.target);
      return target === intent.target ? intent : { ...intent, target };
    }
    case "splitParagraph": {
      if (intent.to !== undefined && !isCaret(intent.at, intent.to))
        return intent;
      const at = outsideField(document, intent.at);
      if (at === intent.at) return intent;
      return {
        ...intent,
        at,
        ...(intent.to === undefined ? {} : { to: at }),
      };
    }
    default:
      return intent;
  }
};
