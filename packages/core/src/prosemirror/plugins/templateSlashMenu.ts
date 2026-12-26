/**
 * Template slash-menu trigger plugin.
 *
 * Watches the template editor for a `/` typed at a marker boundary (start of a
 * text block or right after whitespace) and tracks the query the author types
 * after it. The plugin owns only the *trigger* state — `{active, from, query}` —
 * and the keyboard contract while active; the floating menu UI and the actual
 * marker insertion live in the host (template-studio), which subscribes via
 * {@link TemplateSlashMenuPluginOptions.onChange} and resolves keys via
 * {@link TemplateSlashMenuPluginOptions.onKeyAction}.
 *
 * The trigger guard is deliberately strict so the menu never misfires inside
 * ordinary legal prose: dates (`30/06`), `and/or`, and URLs all have a non-space
 * char before the `/`, so only a leading or post-whitespace `/` opens the menu.
 *
 * The host replaces the trigger with a marker through the editor. Removing
 * the slash closes the menu. A host may also dismiss it without editing.
 */

import type {
  EditorState,
  PluginKey,
  PluginSpec,
  Transaction,
} from "prosemirror-state";
import { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { RepeatMessage } from "../../internal/placeRange";
import type { ViewStatePlugin } from "../../internal/viewStatePlugins";
import { hasEditorCommandOwner } from "../executeEditorCommand";
import { createPluginKeyOwner } from "../pluginKeyOwner";
import { getTemplateDirectives } from "./templateDirectives";

export type TemplateSlashMenuState =
  | { active: false; from: null; to: null; query: "" }
  | { active: true; from: number; to: number; query: string };

const IDLE: TemplateSlashMenuState = {
  active: false,
  from: null,
  to: null,
  query: "",
};

/**
 * Keyboard intents the plugin forwards to the host while the menu is open. The
 * host owns the highlighted row and the menu list, so it decides whether each
 * key is consumed; returning `true` lets the plugin `preventDefault` the event.
 */
export type TemplateSlashMenuKeyAction =
  "up" | "down" | "forward" | "back" | "commit" | "dismiss";

export type TemplateSlashMenuPluginOptions = {
  /** Fires whenever the trigger state changes (open, query edit, close). */
  onChange?: (state: TemplateSlashMenuState) => void;
  /**
   * Resolve a navigation/commit key while the menu is open. Returns `true` when
   * the host consumed it (so the plugin swallows the event).
   *  - `up`/`down`    move the highlighted row.
   *  - `forward`      ArrowRight: enter a submenu row.
   *  - `back`         ArrowLeft: step out of a submenu.
   *  - `commit`       Enter: the host inserts the marker, then dispatches a
   *                   clearing transaction; the plugin does not mutate the doc.
   *  - `dismiss`      Escape: the host backs out of a submenu and returns `true`
   *                   to keep the menu open, or returns `false` to let the
   *                   plugin tear the trigger down.
   */
  onKeyAction?: (action: TemplateSlashMenuKeyAction) => boolean;
};

type OpenMeta = { type: "open"; from: number; query: string };
type ClearMeta = { type: "clear" };
type Meta = OpenMeta | ClearMeta;

// Letters, digits, and the marker-name connectors. A `/` query keeps matching
// while the author types a field name; a space or any other char ends it. Mirror
// the field-path grammar (`isFieldPath`) so the live query is always a candidate
// new field name.
const QUERY_CHAR = /[\p{L}\p{N}_.-]/u;

export const templateSlashMenuKey: Readonly<{
  key: string;
  createKey: () => PluginKey<TemplateSlashMenuState>;
  owns: (plugin: Plugin<TemplateSlashMenuState>) => boolean;
  get: (state: EditorState) => Plugin<TemplateSlashMenuState> | undefined;
  getState: (state: EditorState) => TemplateSlashMenuState | undefined;
}> = createPluginKeyOwner<TemplateSlashMenuState>("templateSlashMenu");

const repeatTemplateSlashMenu: RepeatMessage = ({ told, tr, place }) => {
  const meta = told.getMeta(templateSlashMenuKey) as Meta | undefined;
  tr.setMeta(
    templateSlashMenuKey,
    meta?.type === "open"
      ? { ...meta, from: place({ from: meta.from, to: meta.from + 1 }).from }
      : meta,
  );
};

/** Whether the char immediately before `pos` is a marker boundary (start of the
 *  text block or whitespace). This is the misfire guard: a `/` mid-token (dates,
 *  URLs, and/or) has a word char before it and never opens the menu. */
const atTriggerBoundary = (state: EditorState, pos: number): boolean => {
  const $pos = state.doc.resolve(pos);
  const offset = $pos.parentOffset;
  if (offset === 0) {
    return true;
  }
  const before = $pos.parent.textBetween(offset - 1, offset, "\n", "\n");
  return before === "" || /\s/u.test(before);
};

/** Whether `pos` falls strictly inside an existing template directive. The
 *  slash activations insert markers as raw text rather than going through
 *  `insertInline`'s overlap guard, so opening here would nest markers — e.g. a
 *  `/` typed after `if ` inside `{% if condition %}` could produce
 *  `{% if {{ field }} %}`, which the scanner/fill grammar cannot interpret.
 *  Boundaries are exclusive: a caret right before `{{` or after `}}` is fine. */
const insideDirective = (state: EditorState, pos: number): boolean =>
  getTemplateDirectives(state).some(
    (range) => pos > range.from && pos < range.to,
  );

/** Whether the `/` that opened the trigger is still present at `from`. */
const slashStillAt = (state: EditorState, from: number): boolean => {
  if (from < 0 || from > state.doc.content.size) {
    return false;
  }
  const $from = state.doc.resolve(from);
  if ($from.parentOffset >= $from.parent.content.size) {
    return false;
  }
  return (
    $from.parent.textBetween(
      $from.parentOffset,
      $from.parentOffset + 1,
      "\n",
      "\n",
    ) === "/"
  );
};

/**
 * The query the author has typed, read from the tracked trigger RANGE
 * `[from, to]` rather than the caret. `to` is carried through every transaction
 * by position mapping (it grows as the author types at the query end), so the
 * query is immune to the paged editor's relayout selection churn — the caret can
 * momentarily land anywhere without affecting it. Because the range only ever
 * grows with typed input, it never swallows prose that already followed the `/`.
 *
 * Returns the query string, or `null` when the span contains a terminator (a
 * typed space or punctuation) — the command is over.
 */
const readRangeQuery = (
  state: EditorState,
  from: number,
  to: number,
): string | null => {
  const start = from + 1;
  if (to <= start) {
    return "";
  }
  const text = state.doc.textBetween(start, to, "\n", "\n");
  for (const char of text) {
    if (!QUERY_CHAR.test(char)) {
      return null;
    }
  }
  return text;
};

const sameState = (
  a: TemplateSlashMenuState,
  b: TemplateSlashMenuState,
): boolean => a.active === b.active && a.from === b.from && a.query === b.query;

const canOpen = (state: EditorState, from: number): boolean =>
  state.selection.empty &&
  state.selection.from === from &&
  !getTemplateSlashMenu(state).active &&
  atTriggerBoundary(state, from) &&
  !insideDirective(state, from);

/** Attach the trigger to the authorized typing transaction, so refused
 * input cannot open the menu and the slash is a single undoable edit. */
export const markTemplateSlashInput = (
  state: EditorState,
  from: number,
  transaction: Transaction,
): void => {
  if (templateSlashMenuKey.get(state) && canOpen(state, from)) {
    transaction.setMeta(templateSlashMenuKey, {
      type: "open",
      from,
      query: "",
    } satisfies OpenMeta);
  }
};

const tryOpenTrigger = (view: EditorView): boolean => {
  // A managed view handles text through beforeinput, including keyboards
  // which send no keydown. Let that event reach the session.
  if (hasEditorCommandOwner(view)) return false;
  const { from } = view.state.selection;
  if (!canOpen(view.state, from)) return false;
  const tr = view.state.tr.insertText("/", from);
  markTemplateSlashInput(view.state, from, tr);
  view.dispatch(tr);
  return true;
};

const mapTrigger = (
  tr: Transaction,
  range: Extract<TemplateSlashMenuState, { active: true }>,
) => {
  const start = tr.mapping.mapResult(range.from, -1);
  if (!start.deletedAcross) {
    return { from: start.pos, to: tr.mapping.map(range.to) };
  }

  // A canonical projection replaces the entire edited paragraph. Its map
  // collapses both endpoints to block edges. Keep the span only when the
  // surrounding content still brackets the same slash in the same paragraph.
  const { from } = range;
  if (from >= tr.doc.content.size) return null;
  const before = tr.before.resolve(from);
  const after = tr.doc.resolve(from);
  if (
    before.start() !== after.start() ||
    !before.parent.sameMarkup(after.parent)
  )
    return null;
  const to = range.to + (after.end() - before.end());
  if (
    to <= from ||
    !tr.before
      .slice(before.start(), from)
      .eq(tr.doc.slice(after.start(), from)) ||
    !tr.before.slice(range.to, before.end()).eq(tr.doc.slice(to, after.end()))
  )
    return null;
  return { from, to };
};

export const templateSlashMenuPlugin = (
  options: TemplateSlashMenuPluginOptions = {},
): Plugin<TemplateSlashMenuState> => {
  const spec: PluginSpec<TemplateSlashMenuState> = {
    key: templateSlashMenuKey.createKey(),
    viewState: {
      key: templateSlashMenuKey.key,
      repeat: repeatTemplateSlashMenu,
    } satisfies ViewStatePlugin,
    state: {
      init: () => IDLE,
      apply: (tr, value, _oldState, newState) => {
        const meta = tr.getMeta(templateSlashMenuKey) as Meta | undefined;
        if (meta?.type === "clear") {
          return IDLE;
        }
        if (meta?.type === "open") {
          if (!slashStillAt(newState, meta.from)) return IDLE;
          // The query span starts empty: `to` sits just after the `/` and grows
          // as the author types (carried by the position mapping below).
          return {
            active: true,
            from: meta.from,
            to: meta.from + 1,
            query: meta.query,
          };
        }
        if (!value.active) {
          return value;
        }
        const range = mapTrigger(tr, value);
        if (!range) return IDLE;
        const { from, to } = range;
        // The `/` itself being deleted closes the menu.
        if (!slashStillAt(newState, from)) {
          return IDLE;
        }
        // A selection change that leaves the trigger closes the menu: a range
        // selection, or a collapsed caret moved outside the `/query` span (a
        // click elsewhere in the block). Typing is a docChanged transaction
        // handled above, so this never fires mid-type; and the span is the
        // mapped `[from, to]`, not the live caret, so a momentary relayout
        // re-assertion at the query end stays inside it.
        if (tr.selectionSet) {
          const { selection } = newState;
          if (
            !selection.empty ||
            selection.from < from ||
            selection.from > to
          ) {
            return IDLE;
          }
        }
        // A terminator (space/punctuation) typed inside the range ends it.
        const query = readRangeQuery(newState, from, to);
        if (query === null) {
          return IDLE;
        }
        return { active: true, from, to, query };
      },
    },
    view: (view) => {
      let previous = getTemplateSlashMenu(view.state);
      return {
        destroy: () => {
          if (previous.active && !getTemplateSlashMenu(view.state).active)
            options.onChange?.(IDLE);
        },
        update: (editorView) => {
          const current = getTemplateSlashMenu(editorView.state);
          if (sameState(previous, current)) return;
          previous = current;
          options.onChange?.(current);
        },
      };
    },
    props: {
      // Plain ProseMirror hosts can deliver text without a keydown.
      handleTextInput: (view, _from, _to, text) => {
        if (text !== "/") {
          return false;
        }
        return tryOpenTrigger(view);
      },
      handleKeyDown: (view, event) => {
        if (
          view.editable === false ||
          view.composing ||
          event.isComposing ||
          event.keyCode === 229
        )
          return false;
        const current = templateSlashMenuKey.getState(view.state) ?? IDLE;
        // Plain views also accept the resolved key (e.g. Shift+7).
        if (
          !current.active &&
          event.key === "/" &&
          !event.metaKey &&
          !event.ctrlKey &&
          !event.altKey
        ) {
          if (tryOpenTrigger(view)) {
            event.preventDefault();
            return true;
          }
          return false;
        }
        if (!current.active) {
          return false;
        }
        const isMod = event.metaKey || event.ctrlKey || event.altKey;
        if (isMod || event.shiftKey) {
          return false;
        }
        const action = keyToAction(event.key);
        if (action === null) {
          return false;
        }
        const handledByHost = options.onKeyAction?.(action) ?? false;
        // Escape is the only key that can fall through to dismiss: when the host
        // does not consume it (already at the root level), tear the trigger
        // down. Every other navigation key is swallowed while the menu is open
        // so the document caret never moves out from under it, even when the
        // host treats the key as a no-op (e.g. ArrowRight on a non-submenu row).
        if (action === "dismiss" && !handledByHost) {
          view.dispatch(clearTemplateSlashMenu(view.state.tr));
        }
        event.preventDefault();
        return true;
      },
    },
  };
  return new Plugin(spec);
};

const keyToAction = (key: string): TemplateSlashMenuKeyAction | null => {
  if (key === "ArrowUp") {
    return "up";
  }
  if (key === "ArrowDown") {
    return "down";
  }
  if (key === "ArrowRight") {
    return "forward";
  }
  if (key === "ArrowLeft") {
    return "back";
  }
  if (key === "Enter") {
    return "commit";
  }
  if (key === "Escape") {
    return "dismiss";
  }
  return null;
};

// -- Public read / command API -------------------------------------

export const getTemplateSlashMenu = (
  state: EditorState,
): TemplateSlashMenuState => templateSlashMenuKey.getState(state) ?? IDLE;

/** Clear the trigger. Set on the host's marker-insert transaction so the
 *  insertion and the teardown commit together. */
export const clearTemplateSlashMenu = (tr: Transaction): Transaction =>
  tr.setMeta(templateSlashMenuKey, { type: "clear" } satisfies ClearMeta);

/** Delete just the query chars typed after `/`, keeping the `/` and the trigger
 *  active so a submenu can start its own search from a blank query. No-op (and
 *  returns the unmodified state) when no trigger is active or the query is
 *  already empty. */
export const resetTemplateSlashQuery = (
  state: EditorState,
): Transaction | null => {
  const current = getTemplateSlashMenu(state);
  if (!current.active) {
    return null;
  }
  const queryStart = current.from + 1;
  const queryEnd = current.to;
  if (queryEnd <= queryStart) {
    return null;
  }
  return state.tr.delete(queryStart, queryEnd);
};

/** Delete the `/query` the author typed, returning the PM range it occupied so
 *  the host can insert a marker in its place. Returns null when no trigger is
 *  active. The returned transaction also clears the trigger state. */
export const consumeTemplateSlashQuery = (
  state: EditorState,
): { tr: Transaction; from: number; to: number } | null => {
  const current = getTemplateSlashMenu(state);
  if (!current.active) {
    return null;
  }
  const from = current.from;
  // The tracked range end IS the end of the `/query` span (mapped through every
  // edit), so deleting [from, to] removes the `/` and the whole typed query even
  // when the caret sits inside it (e.g. clicking after `/cli` in `/client`).
  const to = current.to;
  const tr = state.tr.delete(from, to);
  clearTemplateSlashMenu(tr);
  return { tr, from, to };
};
