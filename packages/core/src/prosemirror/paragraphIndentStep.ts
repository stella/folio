/**
 * One Increase/Decrease Indent step, and when Tab and Shift+Tab take it.
 *
 * Outside a list, Tab types a tab character, and a typed character replaces
 * the selection. A selection over two or more paragraphs is different: Tab
 * steps the left indent (`w:ind/@w:left`) of every one of them by one indent
 * step, as Increase Indent does, and keeps their text; Shift+Tab steps it
 * back. A selection holding a list paragraph is the list's: Tab never states
 * a left indent over a list level's. The keymap and the canonical input
 * boundary both ask this module, so the two agree.
 */
import { panic } from "better-result";
import type { Node as PMNode, ResolvedPos } from "prosemirror-model";
import type { Command, EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { expectParagraphAttrs } from "./attrs";
import {
  type CanonicalCommandIntent,
  withCanonicalCommand,
} from "./canonicalCommands";
import {
  effectiveParagraphNumberingReference,
  paragraphNumberingSourcesFromBoundary,
} from "./numberingAttr";
import { recordReplacedParagraphProperties } from "./paragraphPropertyCarry";
import { makeRevisionInfo, SUGGESTION_META } from "./suggestionCommands";

/** One indent step: half an inch. */
export const INDENT_STEP_TWIPS = 720;

export type IndentStepDirection = "increase" | "decrease";

/** Whether the paragraph's own or its style's numbering makes it a list one. */
const isNumbered = (paragraph: PMNode): boolean => {
  const attrs = expectParagraphAttrs(paragraph);
  return (
    effectiveParagraphNumberingReference(
      paragraphNumberingSourcesFromBoundary({
        numPr: attrs.numPr,
        numPrFromStyle: attrs.numPrFromStyle,
      }),
    ) !== undefined
  );
};

/**
 * The left indent one step gives `paragraph`, or `null` to state none.
 * A decrease stops at the margin.
 */
export const steppedIndentLeft = (
  paragraph: PMNode,
  direction: IndentStepDirection,
  amount: number = INDENT_STEP_TWIPS,
): number | null => {
  const attrs = expectParagraphAttrs(paragraph);
  const current = attrs.indentLeft ?? 0;
  if (direction === "increase") return current + amount;
  const next = Math.max(0, current - amount);
  // A paragraph that states no left indent reads its style's or its numbering
  // level's, so reaching zero over either has to be stated.
  const inherited = attrs._resolvedFormatting?.indentLeft ?? 0;
  return next > 0 || inherited > 0 || isNumbered(paragraph) ? next : null;
};

/** Whether no paragraph follows the one `$position` is in. */
const endsDocument = ($position: ResolvedPos): boolean => {
  let later = false;
  $position.doc.nodesBetween(
    $position.after(),
    $position.doc.content.size,
    (node) => {
      if (node.type.name === "paragraph") later = true;
      return !later;
    },
  );
  return !later;
};

/**
 * The paragraphs Tab and Shift+Tab step, by position, or `null` when the key
 * keeps its plain meaning: a caret, a selection inside one paragraph,
 * selected cells, or a selection holding a list paragraph.
 *
 * A selection that ends at the very start of a later paragraph holds only the
 * mark before it, so that paragraph does not count, unless it is the empty
 * last paragraph of the document.
 */
export const tabIndentParagraphs = (
  state: EditorState,
): readonly number[] | null => {
  const { selection, doc } = state;
  if (selection.empty || selection instanceof CellSelection) return null;
  const positions: number[] = [];
  doc.nodesBetween(selection.from, selection.to, (node, position) => {
    if (node.type.name !== "paragraph") return true;
    positions.push(position);
    return false;
  });
  const { $to } = selection;
  if (
    positions.length > 1 &&
    $to.parent.type.name === "paragraph" &&
    $to.parentOffset === 0 &&
    !($to.parent.content.size === 0 && endsDocument($to))
  )
    positions.pop();
  if (positions.length < 2) return null;
  return positions.some((position) => {
    const paragraph = doc.nodeAt(position);
    return paragraph !== null && isNumbered(paragraph);
  })
    ? null
    : positions;
};

/** The canonical edits of a Tab or Shift+Tab indent step, if it applies. */
export const tabIndentIntents = (
  state: EditorState,
  direction: IndentStepDirection,
): CanonicalCommandIntent[] | undefined =>
  tabIndentParagraphs(state)?.map((position) => {
    const paragraph =
      state.doc.nodeAt(position) ?? panic(`No paragraph at ${position}.`);
    return {
      type: "formatParagraph",
      at: position + 1,
      patch: { indentLeft: steppedIndentLeft(paragraph, direction) },
    };
  });

/** Tab (`increase`) or Shift+Tab (`decrease`) over selected paragraphs. */
export const tabIndent = (direction: IndentStepDirection): Command =>
  withCanonicalCommand(
    (state, dispatch) => {
      const positions = tabIndentParagraphs(state);
      if (positions === null) return false;
      if (dispatch) {
        const tr = state.tr;
        // Suggesting, each indent is a tracked paragraph property change.
        const revision = makeRevisionInfo(state);
        for (const position of positions) {
          const paragraph =
            tr.doc.nodeAt(position) ?? panic(`No paragraph at ${position}.`);
          tr.setNodeMarkup(position, undefined, {
            ...paragraph.attrs,
            indentLeft: steppedIndentLeft(paragraph, direction),
          });
          if (revision)
            recordReplacedParagraphProperties({
              tr,
              position,
              replaced: paragraph,
              revision,
            });
        }
        if (revision) tr.setMeta(SUGGESTION_META, true);
        dispatch(tr.scrollIntoView());
      }
      return true;
    },
    (state) => tabIndentIntents(state, direction),
  );
