import { panic } from "better-result";
import type { Node as PMNode, ResolvedPos } from "prosemirror-model";
import {
  type Command,
  type EditorState,
  Plugin,
  type Transaction,
} from "prosemirror-state";

import type { NumberingMap } from "../../../docx/numberingParser";
import {
  paragraphNumberingLevel,
  paragraphNumberingReferenceId,
} from "../../../docx/numberingReference";
import { expectParagraphAttrs } from "../../attrs";
import { withCanonicalCommand } from "../../canonicalCommands";
/**
 * List Extension — list commands + keymaps
 *
 * No schema contribution — lists use paragraph attrs (numPr).
 * Provides: toggle bullet/number, indent/outdent, enter/backspace handling.
 */
import { InputRule, inputRules, undoInputRule } from "../../inputRules";
import {
  LIST_MARKER_PATTERN,
  listRequestsForMarker,
} from "../../listAutoformatMarkers";
import { CLEARED_LIST_RENDERING_ATTRS } from "../../listMarker";
import {
  applyParagraphUpdates,
  continueNumbering,
  listItemAttrs,
  type ListRequest,
  resolveListTarget,
  restartNumbering,
  setNumberingValue,
} from "../../listNumbering";
import { type ListType, resolveListState } from "../../listState";
import {
  effectiveParagraphNumberingReference,
  paragraphNumberingAttr,
  paragraphNumberingSourcesFromBoundary,
  removedNumberingAttr,
} from "../../numberingAttr";
import { styleResolvedParagraphFormatting } from "../../paragraphFormattingProvenance";
import {
  type IndentStepDirection,
  tabIndent,
  tabKeyAction,
} from "../../paragraphIndentStep";
import { getDocumentNumbering } from "../../plugins/documentNumbering";
import { getDocumentStyleResolver } from "../../plugins/documentStyleState";
import type { RunStyleResolver } from "../../runStyleFormatting";
import type { ParagraphAttrs, ParagraphAttrsPatch } from "../../schema/nodes";
import {
  listLevelAttrPatch,
  listLevelIndentRemovalPatch,
} from "../../styles/resolvedStyleAttrs";
import {
  makeRevisionInfo,
  SUGGESTED_TEXT_INPUT_META,
  SUGGESTION_META,
  suggestRangeDeletion,
} from "../../suggestionCommands";
import { createExtension } from "../create";
import { goToNextCell, goToPrevCell } from "../nodes/TableExtension";
import { Priority } from "../types";
import type { Extension, ExtensionRuntime } from "../types";

// ============================================================================
// CHAIN COMMANDS HELPER
// ============================================================================

function chainCommands(...commands: Command[]): Command {
  return (state, dispatch, view) => {
    for (const cmd of commands) {
      if (cmd(state, dispatch, view)) {
        return true;
      }
    }
    return false;
  };
}

const isListParagraphStyle = (
  styleId: string | null | undefined,
  styleResolver: RunStyleResolver | null | undefined,
): boolean => {
  if (!styleId) {
    return false;
  }
  if (styleId.toLowerCase() === "listparagraph") {
    return true;
  }
  return (
    styleResolver?.getStyle(styleId)?.name?.toLowerCase() === "list paragraph"
  );
};

const STYLE_GOVERNED_NON_INDENT_KEYS = [
  "alignment",
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "lineSpacingRule",
  "snapToGrid",
  "contextualSpacing",
  "keepNext",
  "keepLines",
  "widowControl",
  "pageBreakBefore",
  "outlineLevel",
  "borders",
  "shading",
  "tabs",
] as const;

function clearListAttrs(
  attrs: ParagraphAttrs,
  numbering: NumberingMap | null,
  styleResolver?: RunStyleResolver | null,
): Record<string, unknown> {
  const removingListStyle = isListParagraphStyle(attrs.styleId, styleResolver);
  const baseFormatting = removingListStyle
    ? styleResolver?.resolveParagraphStyle(undefined).paragraphFormatting
    : undefined;
  let attrsForIndentRemoval: ParagraphAttrs = attrs;
  const styleReprojection: Record<string, unknown> = {};
  let nextNumPrFromStyle = attrs.numPrFromStyle;
  if (removingListStyle) {
    const {
      _styleResolvedFormatting: _omitted,
      styleId: _omittedStyleId,
      ...rest
    } = attrs;
    const resolvedBase = styleResolvedParagraphFormatting(baseFormatting);
    attrsForIndentRemoval = {
      ...rest,
      ...(resolvedBase === undefined
        ? {}
        : { _styleResolvedFormatting: resolvedBase }),
    };
    styleReprojection["styleId"] = null;
    nextNumPrFromStyle =
      baseFormatting?.numPr === undefined
        ? undefined
        : paragraphNumberingAttr(baseFormatting.numPr);
    styleReprojection["numPrFromStyle"] = nextNumPrFromStyle ?? null;
    const previousResolved = attrs._resolvedFormatting;
    const original = attrs._originalFormatting;
    for (const key of STYLE_GOVERNED_NON_INDENT_KEYS) {
      const hasDirectOverride = original?.[key] !== undefined;
      if (hasDirectOverride) continue;
      const inheritedFromRemovedStyle =
        previousResolved?.[key] !== undefined &&
        attrs[key] === previousResolved[key];
      const unsetOnRemovedStyle =
        previousResolved?.[key] === undefined &&
        attrs[key] == null &&
        baseFormatting?.[key] !== undefined;
      if (inheritedFromRemovedStyle || unsetOnRemovedStyle) {
        styleReprojection[key] = baseFormatting?.[key] ?? null;
        if (key === "alignment") {
          styleReprojection["alignmentFromStyle"] = baseFormatting?.alignment;
        }
      }
    }
    if (
      original?.contextualSpacing === undefined &&
      !("contextualSpacing" in styleReprojection)
    ) {
      styleReprojection["contextualSpacing"] =
        baseFormatting?.contextualSpacing ?? null;
    }
  }
  return {
    ...attrs,
    ...listLevelIndentRemovalPatch(attrsForIndentRemoval, numbering),
    ...styleReprojection,
    numPr: removedNumberingAttr(nextNumPrFromStyle),
    ...CLEARED_LIST_RENDERING_ATTRS,
  };
}

const hasActiveListNumbering = (attrs: ParagraphAttrs): boolean =>
  effectiveParagraphNumberingReference(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  ) !== undefined;

// ============================================================================
// LIST COMMANDS
// ============================================================================

type ActiveListType = Exclude<ListType, "none">;

type ParagraphInRange = { pos: number; node: PMNode };

const paragraphsBetween = (
  doc: PMNode,
  from: number,
  to: number,
): ParagraphInRange[] => {
  const paragraphs: ParagraphInRange[] = [];
  doc.nodesBetween(from, to, (node, pos) => {
    if (node.type.name !== "paragraph") {
      return true;
    }
    paragraphs.push({ pos, node });
    return false;
  });
  return paragraphs;
};

type NumberParagraphsOptions = {
  state: EditorState;
  /** Positions `from` and `to` are in `tr.doc`. */
  tr: Transaction;
  from: number;
  to: number;
  requests: readonly ListRequest[];
};

/**
 * Make every paragraph from `from` to `to` an item of one list: the list next
 * to them when it matches, else a new one (see `listNumbering.ts`). One
 * target for the whole range, so a selection of plain paragraphs becomes one
 * list rather than one list apiece.
 */
const numberParagraphs = ({
  state,
  tr,
  from,
  to,
  requests,
}: NumberParagraphsOptions): boolean => {
  const target = resolveListTarget({
    numbering: getDocumentNumbering(state),
    $from: tr.doc.resolve(from),
    $to: tr.doc.resolve(to),
    requests,
  });
  if (!target) {
    return false;
  }
  applyParagraphUpdates({
    tr,
    state,
    updates: paragraphsBetween(tr.doc, from, to).map(({ pos, node }) => ({
      pos,
      node,
      // The definition, not the id, says what the paragraph now renders: the
      // full attr group, so the painter, the next command and the save all
      // read the same level.
      next: listItemAttrs(
        expectParagraphAttrs(node),
        {
          numId: target.numId,
          ilvl:
            paragraphNumberingLevel(
              effectiveParagraphNumberingReference(
                paragraphNumberingSourcesFromBoundary({
                  numPr: expectParagraphAttrs(node).numPr,
                  numPrFromStyle: expectParagraphAttrs(node).numPrFromStyle,
                }),
              ),
            ) ?? target.ilvl,
        },
        target.numbering,
      ),
    })),
  });
  return true;
};

function toggleList(intent: ActiveListType): Command {
  return (state, dispatch) => {
    const { $from, $to } = state.selection;

    const paragraph = $from.parent;
    if (paragraph.type.name !== "paragraph") {
      return false;
    }
    if (!dispatch) {
      return true;
    }

    const numbering = getDocumentNumbering(state);
    const isItemOfKind = (node: PMNode): boolean =>
      resolveListState(
        numbering,
        effectiveParagraphNumberingReference(
          paragraphNumberingSourcesFromBoundary({
            numPr: expectParagraphAttrs(node).numPr,
            numPrFromStyle: expectParagraphAttrs(node).numPrFromStyle,
          }),
        ),
      ).type === intent;
    const tr = state.tr;
    if (isItemOfKind(paragraph)) {
      // Only the items of that kind leave it: a plain paragraph in the
      // selection has nothing to clear and nothing to track.
      applyParagraphUpdates({
        tr,
        state,
        updates: paragraphsBetween(state.doc, $from.pos, $to.pos)
          .filter(({ node }) => isItemOfKind(node))
          .map(({ pos, node }) => ({
            pos,
            node,
            next: clearListAttrs(
              expectParagraphAttrs(node),
              getDocumentNumbering(state),
              getDocumentStyleResolver(state),
            ),
          })),
      });
    } else {
      numberParagraphs({
        state,
        tr,
        from: $from.pos,
        to: $to.pos,
        requests: [{ kind: intent }],
      });
    }
    dispatch(tr.scrollIntoView());
    return true;
  };
}

export const toggleBulletList: Command = withCanonicalCommand(
  (state, dispatch) => toggleList("bullet")(state, dispatch),
  () => [{ type: "toggleList", kind: "bullet" }],
);

export const toggleNumberedList: Command = withCanonicalCommand(
  (state, dispatch) => toggleList("numbered")(state, dispatch),
  () => [{ type: "toggleList", kind: "decimal" }],
);

const attrsForListLevel = (
  state: EditorState,
  attrs: ParagraphAttrs,
  level: number,
): ParagraphAttrsPatch => {
  const numbering = effectiveParagraphNumberingReference(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  if (numbering === undefined)
    panic("Cannot change the level of a list without a numbering id");
  return {
    ...attrs,
    ...listLevelAttrPatch(attrs, level, getDocumentNumbering(state)),
  };
};

const increaseListLevel: Command = (state, dispatch) => {
  const { $from } = state.selection;
  const paragraph = $from.parent;

  if (paragraph.type.name !== "paragraph") {
    return false;
  }
  const attrs = expectParagraphAttrs(paragraph);
  if (!hasActiveListNumbering(attrs)) {
    return false;
  }

  const currentLevel =
    effectiveParagraphNumberingReference(
      paragraphNumberingSourcesFromBoundary({
        numPr: attrs.numPr,
        numPrFromStyle: attrs.numPrFromStyle,
      }),
    )?.ilvl ?? 0;
  if (currentLevel >= 8) {
    return false;
  }

  if (!dispatch) {
    return true;
  }

  const paragraphPos = $from.before($from.depth);

  dispatch(
    state.tr
      .setNodeMarkup(paragraphPos, undefined, {
        ...attrsForListLevel(state, attrs, currentLevel + 1),
      })
      .scrollIntoView(),
  );

  return true;
};

const decreaseListLevel: Command = (state, dispatch) => {
  const { $from } = state.selection;
  const paragraph = $from.parent;

  if (paragraph.type.name !== "paragraph") {
    return false;
  }
  const attrs = expectParagraphAttrs(paragraph);
  if (!hasActiveListNumbering(attrs)) {
    return false;
  }

  const currentLevel =
    effectiveParagraphNumberingReference(
      paragraphNumberingSourcesFromBoundary({
        numPr: attrs.numPr,
        numPrFromStyle: attrs.numPrFromStyle,
      }),
    )?.ilvl ?? 0;

  if (!dispatch) {
    return true;
  }

  const paragraphPos = $from.before($from.depth);

  if (currentLevel <= 0) {
    dispatch(
      state.tr
        .setNodeMarkup(paragraphPos, undefined, {
          ...clearListAttrs(
            attrs,
            getDocumentNumbering(state),
            getDocumentStyleResolver(state),
          ),
          indentLeft: null,
          indentFirstLine: null,
          hangingIndent: null,
        })
        .scrollIntoView(),
    );
  } else {
    dispatch(
      state.tr
        .setNodeMarkup(paragraphPos, undefined, {
          ...attrsForListLevel(state, attrs, currentLevel - 1),
        })
        .scrollIntoView(),
    );
  }

  return true;
};

const removeList: Command = (state, dispatch) => {
  const { $from, $to } = state.selection;

  if (!dispatch) {
    return true;
  }

  let tr = state.tr;
  const seen = new Set<number>();

  state.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
    if (
      node.type.name === "paragraph" &&
      hasActiveListNumbering(expectParagraphAttrs(node)) &&
      !seen.has(pos)
    ) {
      seen.add(pos);
      tr = tr.setNodeMarkup(
        pos,
        undefined,
        clearListAttrs(
          expectParagraphAttrs(node),
          getDocumentNumbering(state),
          getDocumentStyleResolver(state),
        ),
      );
    }
  });

  dispatch(tr.scrollIntoView());
  return true;
};

// ============================================================================
// LIST QUERY HELPERS (exported for toolbar)
// ============================================================================

export function isInList(state: EditorState): boolean {
  const { $from } = state.selection;
  const paragraph = $from.parent;

  if (paragraph.type.name !== "paragraph") {
    return false;
  }
  return hasActiveListNumbering(expectParagraphAttrs(paragraph));
}

export function getListInfo(
  state: EditorState,
): { numId: number; ilvl: number } | null {
  const { $from } = state.selection;
  const paragraph = $from.parent;

  if (paragraph.type.name !== "paragraph") {
    return null;
  }
  const attrs = expectParagraphAttrs(paragraph);
  const numbering = effectiveParagraphNumberingReference(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  if (numbering === undefined) return null;
  return { numId: numbering.numId, ilvl: numbering.ilvl ?? 0 };
}

// ============================================================================
// KEYMAP COMMANDS
// ============================================================================

function exitListOnEmptyEnter(): Command {
  return (state, dispatch) => {
    const { $from, empty } = state.selection;
    if (!empty) {
      return false;
    }

    const paragraph = $from.parent;
    if (paragraph.type.name !== "paragraph") {
      return false;
    }

    const attrs = expectParagraphAttrs(paragraph);
    if (!hasActiveListNumbering(attrs)) {
      return false;
    }

    if (paragraph.textContent.length > 0) {
      return false;
    }

    if (dispatch) {
      const tr = state.tr;
      applyParagraphUpdates({
        tr,
        state,
        updates: [
          {
            pos: $from.before(),
            node: paragraph,
            next: clearListAttrs(
              attrs,
              getDocumentNumbering(state),
              getDocumentStyleResolver(state),
            ),
          },
        ],
      });
      dispatch(tr);
    }
    return true;
  };
}

function splitListItem(): Command {
  return (state, dispatch) => {
    const { $from, empty } = state.selection;
    if (!empty) {
      return false;
    }

    const paragraph = $from.parent;
    if (paragraph.type.name !== "paragraph") {
      return false;
    }

    const attrs = expectParagraphAttrs(paragraph);
    if (!hasActiveListNumbering(attrs)) {
      return false;
    }

    if (dispatch) {
      const { tr } = state;
      const pos = $from.pos;
      const paragraphPos = $from.before();
      const revision = makeRevisionInfo(state);

      tr.split(pos, 1, [
        {
          type: state.schema.nodes["paragraph"]!,
          attrs: { ...paragraph.attrs },
        },
      ]);
      if (revision && paragraph.attrs["pPrMark"] == null) {
        tr.setNodeAttribute(paragraphPos, "pPrMark", {
          kind: "ins",
          info: revision,
        });
        tr.setMeta(SUGGESTION_META, true);
      }

      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

function backspaceExitList(): Command {
  return (state, dispatch) => {
    const { $from, empty } = state.selection;
    if (!empty) {
      return false;
    }

    if ($from.parentOffset !== 0) {
      return false;
    }

    const paragraph = $from.parent;
    if (paragraph.type.name !== "paragraph") {
      return false;
    }

    const attrs = expectParagraphAttrs(paragraph);
    if (!hasActiveListNumbering(attrs)) {
      return false;
    }

    if (dispatch) {
      const tr = state.tr;
      applyParagraphUpdates({
        tr,
        state,
        updates: [
          {
            pos: $from.before(),
            node: paragraph,
            next: clearListAttrs(
              attrs,
              getDocumentNumbering(state),
              getDocumentStyleResolver(state),
            ),
          },
        ],
      });
      dispatch(tr);
    }
    return true;
  };
}

/** The list paragraphs at `covered`, by position, with their attrs. */
const listParagraphsAt = (
  state: EditorState,
  covered: readonly number[],
  visit: (pos: number, attrs: ParagraphAttrs) => void,
) => {
  for (const pos of covered) {
    const node = state.doc.nodeAt(pos);
    if (node?.type.name !== "paragraph") continue;
    const attrs = expectParagraphAttrs(node);
    if (hasActiveListNumbering(attrs)) visit(pos, attrs);
  }
};

/** Tab over the covered list paragraphs: each one level deeper. */
function increaseListIndent(covered: readonly number[]): Command {
  return (state, dispatch) => {
    const positions: { pos: number; attrs: ParagraphAttrs }[] = [];
    listParagraphsAt(state, covered, (pos, attrs) => {
      const currentLevel =
        effectiveParagraphNumberingReference(
          paragraphNumberingSourcesFromBoundary({
            numPr: attrs.numPr,
            numPrFromStyle: attrs.numPrFromStyle,
          }),
        )?.ilvl ?? 0;
      if (currentLevel < 8) positions.push({ pos, attrs });
    });

    if (positions.length === 0) {
      return false;
    }

    if (dispatch) {
      let tr = state.tr;
      for (const { pos, attrs } of positions) {
        tr = tr.setNodeMarkup(
          pos,
          undefined,
          attrsForListLevel(
            state,
            attrs,
            (effectiveParagraphNumberingReference(
              paragraphNumberingSourcesFromBoundary({
                numPr: attrs.numPr,
                numPrFromStyle: attrs.numPrFromStyle,
              }),
            )?.ilvl ?? 0) + 1,
          ),
        );
      }
      dispatch(tr);
    }
    return true;
  };
}

/** Shift+Tab over the covered list paragraphs: each one level up, or out. */
function decreaseListIndent(covered: readonly number[]): Command {
  return (state, dispatch) => {
    const positions: { pos: number; attrs: ParagraphAttrs }[] = [];
    listParagraphsAt(state, covered, (pos, attrs) => {
      positions.push({ pos, attrs });
    });

    if (positions.length === 0) {
      return false;
    }

    if (dispatch) {
      let tr = state.tr;
      for (const { pos, attrs } of positions) {
        const currentLevel =
          effectiveParagraphNumberingReference(
            paragraphNumberingSourcesFromBoundary({
              numPr: attrs.numPr,
              numPrFromStyle: attrs.numPrFromStyle,
            }),
          )?.ilvl ?? 0;
        if (currentLevel <= 0) {
          tr = tr.setNodeMarkup(pos, undefined, {
            ...clearListAttrs(
              attrs,
              getDocumentNumbering(state),
              getDocumentStyleResolver(state),
            ),
            indentLeft: null,
            indentFirstLine: null,
            hangingIndent: null,
          });
        } else {
          tr = tr.setNodeMarkup(pos, undefined, {
            ...attrsForListLevel(state, attrs, currentLevel - 1),
          });
        }
      }
      dispatch(tr);
    }
    return true;
  };
}

function insertTab(): Command {
  return (state, dispatch) => {
    const { schema } = state;
    const tabType = schema.nodes["tab"];

    if (!tabType) {
      return false;
    }

    if (dispatch) {
      const tr = state.tr.replaceSelectionWith(tabType.create());
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

/**
 * Tab (`increase`) or Shift+Tab (`decrease`) outside a table cell, by the
 * rule the canonical input boundary also reads (`tabKeyAction`).
 */
function tabKey(direction: IndentStepDirection): Command {
  const list =
    direction === "increase" ? increaseListIndent : decreaseListIndent;
  const indent = tabIndent(direction);
  const typeTab = insertTab();
  return (state, dispatch, view) => {
    const action = tabKeyAction(state, direction);
    switch (action.kind) {
      case "list":
        // A list already at its deepest level keeps the key and its text.
        list(action.positions)(state, dispatch, view);
        return true;
      case "indent":
        return indent(state, dispatch, view);
      case "plain":
        return direction === "increase" && typeTab(state, dispatch, view);
      default: {
        const unreachable: never = action;
        return unreachable;
      }
    }
  };
}

// goToNextCell/goToPrevCell are imported at the top from table extension for chaining

// ============================================================================
// AUTOFORMAT (list markers typed at the start of a paragraph)
// ============================================================================

/** Whether a typed marker may become a list here at all. */
const acceptsListMarker = (paragraph: PMNode): boolean =>
  paragraph.type.name === "paragraph" &&
  // Toggling a list that already carries numbering would change or remove it.
  paragraphNumberingReferenceId(
    effectiveParagraphNumberingReference(
      paragraphNumberingSourcesFromBoundary({
        numPr: expectParagraphAttrs(paragraph).numPr,
        numPrFromStyle: expectParagraphAttrs(paragraph).numPrFromStyle,
      }),
    ),
  ) === undefined;

/**
 * Replace a typed marker with the list the toolbar button produces: the same
 * target resolution and the same attrs, so an autoformatted list saves exactly
 * like a clicked one. The marker's format and value choose the list (see
 * `listAutoformatMarkers.ts`).
 */
const listAutoformatRule = (): InputRule =>
  new InputRule(LIST_MARKER_PATTERN, (state, match, start, end) => {
    const { $from } = state.selection;
    if (!acceptsListMarker($from.parent)) {
      return null;
    }
    // A rule matches a window of text ending at the caret, so `^` alone would
    // also match a marker typed mid-paragraph in a long one.
    if (start !== $from.start()) {
      return null;
    }
    // While suggesting, the suggestion plugin claims the typed text first;
    // `suggestedListAutoformat` converts the marker after it.
    if (makeRevisionInfo(state)) {
      return null;
    }
    const requests = listRequestsForMarker(match[0]);
    if (!requests) {
      return null;
    }
    const tr = state.tr.delete(start, end);
    return numberParagraphs({ state, tr, from: start, to: start, requests })
      ? tr
      : null;
  });

const liveText = (paragraph: PMNode, end: number): string => {
  let text = "";
  paragraph.forEach((node, offset) => {
    if (
      offset < end &&
      !node.marks.some(({ type }) => type.name === "deletion")
    ) {
      text += node.isText ? (node.text ?? "").slice(0, end - offset) : "\ufffc";
    }
  });
  return text;
};

/**
 * The text before the caret once what is struck has gone: what typing over a
 * selection leaves. A paragraph whose break is struck joins the one after it.
 */
const textBeforeCaretLeft = ($head: ResolvedPos): string => {
  let text = liveText($head.parent, $head.parentOffset);
  const container = $head.node($head.depth - 1);
  for (let index = $head.index($head.depth - 1) - 1; index >= 0; index--) {
    const before = container.child(index);
    const mark = before.attrs["pPrMark"] as { kind?: unknown } | null;
    if (mark?.kind !== "del") break;
    text = liveText(before, before.content.size) + text;
  }
  return text;
};

/**
 * List autoformat while suggesting. The suggestion plugin has already
 * recorded the typed space as a tracked insertion; this follows it with the
 * marker's removal (a retraction of the author's own typing, or a tracked
 * deletion of text that was there before) and the list as a tracked
 * paragraph-property change. The follow-up is appended to the typing
 * transaction, so one undo reverts both, and it is stored as the input rule's
 * last conversion, so Backspace puts the marker back as it does while editing.
 */
const suggestedListAutoformat = (autoformat: Plugin): Plugin =>
  new Plugin({
    appendTransaction(transactions, _oldState, state) {
      if (
        !transactions.some(
          (tr) => tr.getMeta(SUGGESTED_TEXT_INPUT_META) === " ",
        )
      ) {
        return null;
      }
      const { $head, empty } = state.selection;
      if (
        !empty ||
        !makeRevisionInfo(state) ||
        !acceptsListMarker($head.parent)
      ) {
        return null;
      }
      const requests = listRequestsForMarker(textBeforeCaretLeft($head));
      if (!requests) {
        return null;
      }
      const start = $head.start();
      const tr = state.tr;
      if (!suggestRangeDeletion({ state, tr, from: start, to: $head.pos })) {
        return null;
      }
      const from = tr.mapping.map(start);
      if (!numberParagraphs({ state, tr, from, to: from, requests })) {
        return null;
      }
      const caret = tr.mapping.map($head.pos);
      tr.setMeta(autoformat, {
        transform: tr,
        from: caret,
        to: caret,
        text: "",
      });
      return tr;
    },
  });

const listAutoformatPlugins = (): Plugin[] => {
  const autoformat = inputRules({ rules: [listAutoformatRule()] });
  return [autoformat, suggestedListAutoformat(autoformat)];
};

// ============================================================================
// EXTENSION
// ============================================================================

export const ListExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => Extension = createExtension({
  name: "list",
  priority: Priority.High, // Must be before base keymap
  onSchemaReady(): ExtensionRuntime {
    return {
      plugins: listAutoformatPlugins(),
      commands: {
        toggleBulletList: () => toggleBulletList,
        toggleNumberedList: () => toggleNumberedList,
        increaseListLevel: () =>
          withCanonicalCommand(increaseListLevel, () => [
            { type: "changeListLevel", direction: "increase" },
          ]),
        decreaseListLevel: () =>
          withCanonicalCommand(decreaseListLevel, () => [
            { type: "changeListLevel", direction: "decrease" },
          ]),
        removeList: () =>
          withCanonicalCommand(removeList, () => [{ type: "removeList" }]),
        restartNumbering: () => restartNumbering,
        continueNumbering: () => continueNumbering,
        setNumberingValue: (value: number) => setNumberingValue(value),
      },
      keyboardShortcuts: {
        Tab: chainCommands(goToNextCell(), tabKey("increase")),
        "Shift-Tab": chainCommands(goToPrevCell(), tabKey("decrease")),
        "Shift-Enter": () => false, // Let base keymap handle this
        Enter: chainCommands(exitListOnEmptyEnter(), splitListItem()),
        // Backspace right after an autoformat puts the typed marker back.
        Backspace: chainCommands(undoInputRule, backspaceExitList()),
      },
    };
  },
});
