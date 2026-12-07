/**
 * One Increase/Decrease Indent step, and when Tab and Shift+Tab take it.
 *
 * Outside a list, Tab types a tab character, and a typed character replaces
 * the selection. A selection over two or more paragraphs is different: Tab
 * steps the left indent (`w:ind/@w:left`) of every one of them by one indent
 * step, as Increase Indent does, and keeps their text; Shift+Tab steps it
 * back. At the very start of one paragraph Tab indents its first line. A
 * selection holding a list paragraph is the list's: Tab never states a left
 * indent over a list level's. The keymap and the canonical input boundary
 * both act on {@link tabKeyAction}, so the two agree.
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
 * The paragraphs a selection covers, by position. A selection that ends at
 * the very start of a later paragraph holds only the mark before it, so that
 * paragraph does not count, unless it is the empty last paragraph of the
 * document.
 */
const coveredParagraphs = (state: EditorState): number[] => {
  const { selection, doc } = state;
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
  return positions;
};

/** The indent attributes one Tab or Shift+Tab writes on one paragraph. */
type TabIndentPatch = {
  readonly indentLeft?: number | null;
  readonly indentFirstLine?: number | null;
  readonly hangingIndent?: null;
};

/** One paragraph's indent edit, by the paragraph's position. */
export type TabIndentEdit = {
  readonly position: number;
  readonly patch: TabIndentPatch;
};

/**
 * What Tab (`increase`) or Shift+Tab (`decrease`) does at a selection outside
 * a table cell. Both the keymap and the canonical input boundary act on it,
 * so the two never disagree.
 *
 * - `list`: a covered paragraph is a list paragraph, so the list owns the
 *   key: the covered list paragraphs (`positions`) change level and other
 *   paragraphs keep their indent. This holds wherever the selection starts,
 *   in a list paragraph or before one.
 * - `indent`: the key changes indents and keeps the text. Over two or more
 *   paragraphs, each one's left indent (`w:ind/@w:left`) takes one step. At
 *   the very start of one paragraph, Tab sets a first-line indent
 *   (`w:ind/@w:firstLine`) of one step; when the first line already has one
 *   step or more, or hangs, Tab steps the left indent instead. Shift+Tab
 *   clears the paragraph's own first-line indent, and otherwise steps the left
 *   indent back.
 * - `plain`: anywhere else Tab types a tab character over the selection and
 *   Shift+Tab does nothing. A caret in an empty paragraph types a tab: there
 *   is no first line to indent yet.
 */
export type TabKeyAction =
  | { readonly kind: "list"; readonly positions: readonly number[] }
  | { readonly kind: "indent"; readonly edits: readonly TabIndentEdit[] }
  | { readonly kind: "plain" };

const PLAIN: TabKeyAction = { kind: "plain" };

/** The first-line rule at the very start of one paragraph outside a list. */
const firstLineEdit = (
  paragraph: PMNode,
  position: number,
  direction: IndentStepDirection,
): TabKeyAction => {
  const attrs = expectParagraphAttrs(paragraph);
  const firstLine = attrs.indentFirstLine ?? 0;
  // A hanging first line (`w:hanging`, 17.3.1.12) reads as negative, whether
  // the flag or the sign of `indentFirstLine` states it.
  const signed =
    attrs.hangingIndent === true ? -Math.abs(firstLine) : firstLine;
  if (direction === "increase") {
    const patch: TabIndentPatch =
      signed >= 0 && signed < INDENT_STEP_TWIPS
        ? { indentFirstLine: INDENT_STEP_TWIPS, hangingIndent: null }
        : { indentLeft: steppedIndentLeft(paragraph, "increase") };
    return { kind: "indent", edits: [{ position, patch }] };
  }
  if (signed > 0)
    return {
      kind: "indent",
      edits: [
        { position, patch: { indentFirstLine: null, hangingIndent: null } },
      ],
    };
  const indentLeft = steppedIndentLeft(paragraph, "decrease");
  return indentLeft === (attrs.indentLeft ?? null)
    ? PLAIN
    : { kind: "indent", edits: [{ position, patch: { indentLeft } }] };
};

/** What Tab or Shift+Tab does at the selection of `state`; see {@link TabKeyAction}. */
export const tabKeyAction = (
  state: EditorState,
  direction: IndentStepDirection,
): TabKeyAction => {
  const { selection, doc } = state;
  const { $from } = selection;
  if (selection instanceof CellSelection) {
    if ($from.parent.type.name !== "paragraph" || !isNumbered($from.parent))
      return PLAIN;
    const positions: number[] = [];
    doc.nodesBetween(selection.from, selection.to, (node, position) => {
      if (node.type.name !== "paragraph") return true;
      if (isNumbered(node)) positions.push(position);
      return false;
    });
    return { kind: "list", positions };
  }
  const caretParagraph =
    $from.parent.type.name === "paragraph" ? [$from.before()] : [];
  const positions = selection.empty ? caretParagraph : coveredParagraphs(state);
  const paragraphs = positions.map(
    (position) => doc.nodeAt(position) ?? panic(`No paragraph at ${position}.`),
  );
  if (paragraphs.some(isNumbered))
    return {
      kind: "list",
      positions: positions.filter((_, index) => {
        const paragraph = paragraphs[index];
        return paragraph !== undefined && isNumbered(paragraph);
      }),
    };
  if (positions.length > 1)
    return {
      kind: "indent",
      edits: positions.map((position, index) => ({
        position,
        patch: {
          indentLeft: steppedIndentLeft(
            paragraphs[index] ?? panic(`No paragraph at ${position}.`),
            direction,
          ),
        },
      })),
    };
  const [position] = positions;
  const [paragraph] = paragraphs;
  if (
    position === undefined ||
    paragraph === undefined ||
    $from.parentOffset !== 0 ||
    (selection.empty && paragraph.content.size === 0)
  )
    return PLAIN;
  return firstLineEdit(paragraph, position, direction);
};

/** The canonical edits of a Tab or Shift+Tab indent, if the key indents. */
export const tabIndentIntents = (
  state: EditorState,
  direction: IndentStepDirection,
): CanonicalCommandIntent[] | undefined => {
  const action = tabKeyAction(state, direction);
  return action.kind === "indent"
    ? action.edits.map(({ position, patch }) => ({
        type: "formatParagraph",
        at: position + 1,
        patch,
      }))
    : undefined;
};

/** Tab (`increase`) or Shift+Tab (`decrease`) when the key indents. */
export const tabIndent = (direction: IndentStepDirection): Command =>
  withCanonicalCommand(
    (state, dispatch) => {
      const action = tabKeyAction(state, direction);
      if (action.kind !== "indent") return false;
      if (dispatch) {
        const tr = state.tr;
        // Suggesting, each indent is a tracked paragraph property change.
        const revision = makeRevisionInfo(state);
        for (const { position, patch } of action.edits) {
          const paragraph =
            tr.doc.nodeAt(position) ?? panic(`No paragraph at ${position}.`);
          tr.setNodeMarkup(position, undefined, {
            ...paragraph.attrs,
            ...patch,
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
