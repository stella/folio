import { parseFieldInstruction } from "../docx/fieldParser";
import type {
  FieldTextValues,
  FlowBlock,
  ParagraphBlock,
} from "../layout-engine/types";
import type { BookmarkRange } from "./bookmarkRanges";
import { evaluateField } from "./evaluateField";
import { DEFAULT_FIELD_CLOCK } from "./fieldClock";
import type { FieldContext } from "./fieldContext";
import {
  type BookmarkedTextBuilder,
  createBookmarkedText,
} from "./referenceText";

type BookmarkTextInputs = {
  fieldValues?: FieldTextValues;
  seqValues?: ReadonlyMap<number, number>;
};

const NO_BOOKMARK_PAGES: FieldContext["bookmarkPages"] = new Map();
const EMPTY_STRING_STRING: ReadonlyMap<string, string> = new Map();
const EMPTY_NUMBER_NUMBER: ReadonlyMap<number, number> = new Map();

/**
 * Map each bookmark a REF field can repeat to the text it covers in `blocks`.
 * `ranges` come from the document the blocks were laid out from
 * (`bookmarkRanges`), in its positions; the text is the blocks' own, with the
 * field results they show. A paragraph's automatic number is not part of it.
 */
export function buildBookmarkText(
  blocks: readonly FlowBlock[],
  ranges: readonly BookmarkRange[],
  inputs: BookmarkTextInputs = {},
): Map<string, string> {
  if (ranges.length === 0) return new Map();
  const texts = new Map<string, string>();
  const paragraphs = new Map<number, ParagraphBlock>();
  collectParagraphs(blocks, paragraphs);
  for (const range of ranges) {
    const text = createBookmarkedText();
    for (const position of range.paragraphs) {
      const paragraph = paragraphs.get(position);
      if (paragraph) addParagraphText(paragraph, range, text, inputs);
      // A view or a preview may leave a paragraph out of the blocks.
      else text.addUnrepeatable();
      text.endParagraph();
      if (!text.isRepeatable()) break;
    }
    const { reference } = text.finish();
    if (reference !== undefined) texts.set(range.name, reference);
  }
  return texts;
}

function collectParagraphs(
  blocks: readonly FlowBlock[],
  paragraphs: Map<number, ParagraphBlock>,
): void {
  for (const block of blocks) {
    if (block.kind === "paragraph") {
      if (block.pmStart !== undefined && !paragraphs.has(block.pmStart)) {
        paragraphs.set(block.pmStart, block);
      }
    } else if (block.kind === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          collectParagraphs(cell.blocks, paragraphs);
        }
      }
    } else if (block.kind === "textBox") {
      collectParagraphs(block.content, paragraphs);
    }
  }
}

function addParagraphText(
  block: ParagraphBlock,
  { from, to, partlyHidden }: BookmarkRange,
  text: BookmarkedTextBuilder,
  inputs: BookmarkTextInputs,
): void {
  for (const run of block.runs) {
    if (
      run.pmStart === undefined ||
      run.pmStart < from ||
      (run.pmEnd ?? run.pmStart) > to
    ) {
      continue;
    }
    if (run.kind === "tab") {
      if (!run.isDeletion && !run.hidden) text.addText("\t");
    } else if (run.kind === "field") {
      if (run.isDeletion) continue;
      const shown = bookmarkFieldText(run, inputs);
      const saved = partlyHidden.get(run.pmStart);
      if (shown === saved?.result) text.addText(saved.visible);
      else if (!run.hidden) text.addText(shown);
    } else if (
      run.kind === "text" &&
      !run.isDeletion &&
      !run.hidden &&
      run.footnoteRefId === undefined &&
      run.endnoteRefId === undefined
    ) {
      text.addText(run.text);
    }
  }
}

function bookmarkFieldText(
  run: ParagraphBlock["runs"][number],
  inputs: BookmarkTextInputs,
): string {
  if (run.kind !== "field") {
    return "";
  }
  const resolved =
    run.pmStart === undefined
      ? undefined
      : inputs.fieldValues?.get(run.pmStart);
  if (resolved !== undefined) {
    return resolved.type === "fixed" ? resolved.text : resolved.measureText;
  }
  if (run.pmStart === undefined || !inputs.seqValues?.has(run.pmStart)) {
    return run.fallback ?? "";
  }
  const parsed = parseFieldInstruction(run.instruction || run.fieldType);
  if (parsed.type !== "SEQ") {
    return run.fallback ?? "";
  }
  const context: FieldContext = {
    pageNumber: 1,
    totalPages: 1,
    sectionPages: 1,
    bookmarkPages: NO_BOOKMARK_PAGES,
    bookmarkText: EMPTY_STRING_STRING,
    seqValues: inputs.seqValues ?? EMPTY_NUMBER_NUMBER,
    // SEQ reads no clock.
    clock: DEFAULT_FIELD_CLOCK,
  };
  return evaluateField(parsed, context, {
    fallback: run.fallback ?? "",
    instanceId: run.pmStart,
    ...(run.fldLock ? { locked: true } : {}),
  });
}
