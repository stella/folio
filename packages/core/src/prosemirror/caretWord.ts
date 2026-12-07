import type { Node as PMNode } from "prosemirror-model";
import { type EditorState, TextSelection } from "prosemirror-state";

import {
  DICTIONARY_BREAK_SCRIPT,
  dictionaryWordBreaks,
} from "../layout-engine/measure/lineBreakProvider";

/**
 * Characters a word is made of: letters, combining marks, digits, the
 * apostrophes, the soft hyphen and the zero-width (non-)joiners. A space, a
 * hyphen, an underscore and punctuation end a word.
 */
const WORD_CHARACTER = /^[\p{L}\p{M}\p{N}'’­‌‍]$/u;

/** A document range: `from` inclusive, `to` exclusive. */
export type CaretWord = { readonly from: number; readonly to: number };

type WordCharacter = { readonly from: number; readonly to: number };

/**
 * The word characters of a textblock in document order. Text inside a tracked
 * deletion is left out, and so is every inline object, such as a picture or a
 * note reference, which leaves a gap in the positions that ends a word. An
 * inline wrapper's own open and close positions end a word the same way.
 */
const wordCharacters = (
  block: PMNode,
  contentStart: number,
): WordCharacter[] => {
  const characters: WordCharacter[] = [];
  block.descendants((node, offset) => {
    if (!node.isText) return true;
    if (node.marks.some((mark) => mark.type.name === "deletion")) return false;
    let position = contentStart + offset;
    for (const character of node.text ?? "") {
      if (WORD_CHARACTER.test(character)) {
        characters.push({ from: position, to: position + character.length });
      }
      position += character.length;
    }
    return false;
  });
  return characters;
};

/**
 * Thai, Lao, Khmer and Myanmar write words without spaces between them, so a
 * run of word characters in those scripts holds several words. Their
 * boundaries come from dictionary word segmentation, the same the line breaker
 * uses; the caret's word lies between the boundaries around it, and a caret on
 * a boundary is at a word's edge.
 */
const dictionaryWord = (
  text: string,
  offset: number,
): { start: number; end: number } | null => {
  const breaks = dictionaryWordBreaks(text);
  if (breaks.includes(offset)) return null;
  return {
    start: breaks.findLast((index) => index < offset) ?? 0,
    end: breaks.find((index) => index > offset) ?? text.length,
  };
};

/**
 * The word a run format picked at a collapsed caret applies to, or null when
 * the caret is not strictly inside a word. Inside means a word character on
 * both sides of the caret; at a word's edge a format is for the text typed
 * next instead.
 */
export const caretWordAt = (state: EditorState): CaretWord | null => {
  const { selection } = state;
  if (!(selection instanceof TextSelection) || !selection.empty) return null;
  return caretWordAround(state.doc, selection.from);
};

/** The word a caret at document position `position` is strictly inside, or null. */
export const caretWordAround = (
  doc: PMNode,
  position: number,
): CaretWord | null => {
  const $caret = doc.resolve(position);
  if (!$caret.parent.isTextblock) return null;
  const characters = wordCharacters($caret.parent, $caret.start());
  const after = characters.findIndex(({ from }) => from === $caret.pos);
  if (after <= 0 || characters[after - 1]?.to !== $caret.pos) return null;
  let first = after - 1;
  while (first > 0 && characters[first - 1]?.to === characters[first]?.from) {
    first -= 1;
  }
  let last = after;
  while (
    last < characters.length - 1 &&
    characters[last + 1]?.from === characters[last]?.to
  ) {
    last += 1;
  }
  const from = characters[first]?.from;
  const to = characters[last]?.to;
  if (from === undefined || to === undefined) return null;
  const text = doc.textBetween(from, to);
  if (!DICTIONARY_BREAK_SCRIPT.test(text)) return { from, to };
  const word = dictionaryWord(text, $caret.pos - from);
  return word === null
    ? null
    : { from: from + word.start, to: from + word.end };
};
