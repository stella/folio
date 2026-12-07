import type { Node as PMNode } from "prosemirror-model";
import { type EditorState, TextSelection } from "prosemirror-state";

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
 * The word a run format picked at a collapsed caret applies to, or null when
 * the caret is not strictly inside a word. Inside means a word character on
 * both sides of the caret; at a word's edge a format is for the text typed
 * next instead.
 */
export const caretWordAt = (state: EditorState): CaretWord | null => {
  const { selection } = state;
  if (!(selection instanceof TextSelection) || !selection.empty) return null;
  const $caret = selection.$from;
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
  return from === undefined || to === undefined ? null : { from, to };
};
