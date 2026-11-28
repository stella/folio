/**
 * Input rules: replace text the user has just typed when the text before the
 * caret matches a pattern (list markers turning into a list, for example).
 *
 * folio keeps its own small implementation so the editor needs no extra
 * ProseMirror package for it. The plugin state is the last conversion a rule
 * made; `undoInputRule` reverts it and puts the typed text back, which is what
 * Backspace does right after an autoformat. Other plugins may store a
 * conversion of their own through `tr.setMeta(plugin, conversion)`.
 */
import { type EditorState, Plugin, type Transaction } from "prosemirror-state";
import type { Transform } from "prosemirror-transform";
import type { EditorView } from "prosemirror-view";

/** How far back from the caret a rule looks for its match. */
const MAX_MATCH_LENGTH = 500;
/** Placeholder for non-text inline content in the text a rule matches against. */
const LEAF_TEXT = "￼";

export type InputRuleHandler = (
  state: EditorState,
  match: RegExpMatchArray,
  start: number,
  end: number,
) => Transaction | null;

export type InputRuleOptions = {
  /** Whether Backspace right after the rule fires reverts it (default true). */
  undoable?: boolean;
  /** Whether the rule fires inside code blocks: never (default), also, or only there. */
  inCode?: boolean | "only";
};

export class InputRule {
  readonly match: RegExp;
  readonly handler: InputRuleHandler;
  readonly undoable: boolean;
  readonly inCode: boolean | "only";

  constructor(
    match: RegExp,
    handler: InputRuleHandler,
    options: InputRuleOptions = {},
  ) {
    this.match = match;
    this.handler = handler;
    this.undoable = options.undoable ?? true;
    this.inCode = options.inCode ?? false;
  }
}

/** The last conversion an input rule made, kept so it can be undone. */
export type InputRuleConversion = {
  transform: Transform;
  from: number;
  to: number;
  text: string;
};

type InputRulesSpec = { isInputRules: true };

const isInputRulesPlugin = (plugin: Plugin): boolean =>
  (plugin.spec as Partial<InputRulesSpec>).isInputRules === true;

const applyRules = (
  view: EditorView,
  from: number,
  to: number,
  text: string,
  rules: readonly InputRule[],
  plugin: Plugin,
): boolean => {
  if (view.composing) {
    return false;
  }
  const { state } = view;
  const $from = state.doc.resolve(from);
  const inCodeBlock = $from.parent.type.spec.code === true;
  const before =
    $from.parent.textBetween(
      Math.max(0, $from.parentOffset - MAX_MATCH_LENGTH),
      $from.parentOffset,
      null,
      LEAF_TEXT,
    ) + text;
  for (const rule of rules) {
    if (inCodeBlock ? rule.inCode === false : rule.inCode === "only") {
      continue;
    }
    const match = rule.match.exec(before);
    if (!match || match[0].length < text.length) {
      continue;
    }
    const tr = rule.handler(
      state,
      match,
      from - (match[0].length - text.length),
      to,
    );
    if (!tr) {
      continue;
    }
    if (rule.undoable) {
      const conversion: InputRuleConversion = { transform: tr, from, to, text };
      tr.setMeta(plugin, conversion);
    }
    view.dispatch(tr);
    return true;
  }
  return false;
};

/** A plugin that runs `rules` on typed text and remembers the last conversion. */
export const inputRules = ({
  rules,
}: {
  rules: readonly InputRule[];
}): Plugin => {
  const plugin: Plugin<InputRuleConversion | null> =
    new Plugin<InputRuleConversion | null>({
      state: {
        init: () => null,
        apply(tr, previous) {
          const stored = tr.getMeta(plugin) as InputRuleConversion | undefined;
          if (stored) {
            return stored;
          }
          return tr.selectionSet || tr.docChanged ? null : previous;
        },
      },
      props: {
        handleTextInput: (view, from, to, text) =>
          applyRules(view, from, to, text, rules, plugin),
        handleDOMEvents: {
          compositionend: (view) => {
            // The composed text is in the document by now; run the rules on it
            // once the composition has settled.
            setTimeout(() => {
              const { $cursor } = view.state.selection as {
                $cursor?: { pos: number } | null;
              };
              if ($cursor) {
                applyRules(view, $cursor.pos, $cursor.pos, "", rules, plugin);
              }
            });
            return false;
          },
        },
      },
      isInputRules: true,
    });
  return plugin;
};

/**
 * Revert the last input-rule conversion and restore the text that was typed.
 * Applies only directly after a conversion; otherwise returns false.
 */
export const undoInputRule = (
  state: EditorState,
  dispatch?: (tr: Transaction) => void,
): boolean => {
  for (const plugin of state.plugins) {
    if (!isInputRulesPlugin(plugin)) {
      continue;
    }
    const conversion = plugin.getState(state) as
      InputRuleConversion | null | undefined;
    if (!conversion) {
      continue;
    }
    if (dispatch) {
      const tr = state.tr;
      const { transform } = conversion;
      for (let index = transform.steps.length - 1; index >= 0; index--) {
        const step = transform.steps[index];
        const doc = transform.docs[index];
        if (step && doc) {
          tr.step(step.invert(doc));
        }
      }
      if (conversion.text) {
        const marks = tr.doc.resolve(conversion.from).marks();
        tr.replaceWith(
          conversion.from,
          conversion.to,
          state.schema.text(conversion.text, marks),
        );
      } else {
        tr.delete(conversion.from, conversion.to);
      }
      dispatch(tr);
    }
    return true;
  }
  return false;
};
