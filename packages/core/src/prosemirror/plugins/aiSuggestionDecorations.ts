/**
 * AI Suggestion Decorations Plugin
 *
 * Renders pending AI suggestions as non-mutating ProseMirror decorations
 * — subtle dotted underlines on the suggested ranges. The focused
 * suggestion additionally previews its change in the text: the original
 * range is struck through and the suggested text is injected after it
 * as a widget. The document itself is never modified by the suggestion
 * queue; decorations live purely in the view layer.
 *
 * The plugin keeps a `DecorationSet` derived from the suggestion list.
 * Updates are pushed via the `setAISuggestions` meta key, which the
 * Folio editor wires up whenever the suggestion list changes.
 */

import type { Node as PMNode } from "prosemirror-model";
import {
  type EditorState,
  Plugin,
  type PluginKey,
  type Transaction,
} from "prosemirror-state";
import { Decoration, DecorationSet } from "prosemirror-view";

import type {
  AISuggestion,
  AISuggestionSeverity,
} from "../../ai-suggestions/types";
import { committedPositions } from "../../internal/committedPositions";
import type { RepeatMessage } from "../../internal/placeRange";
import type { ViewStatePlugin } from "../../internal/viewStatePlugins";
import { createPluginKeyOwner, type PluginKeyOwner } from "../pluginKeyOwner";

export const aiSuggestionDecorationsKey: Readonly<{
  key: string;
  createKey: () => PluginKey<AISuggestionDecorationState>;
  owns: (plugin: Plugin<AISuggestionDecorationState>) => boolean;
  get: (state: EditorState) => Plugin<AISuggestionDecorationState> | undefined;
  getState: (state: EditorState) => AISuggestionDecorationState | undefined;
}> = createPluginKeyOwner<AISuggestionDecorationState>(
  "aiSuggestionDecorations",
);

const SET_META = "set";
const FOCUS_META = "focus";

type AISuggestionMeta =
  | { type: typeof SET_META; suggestions: AISuggestion[] }
  | { type: typeof FOCUS_META; focusedId: string | null };

const messageOf = (tr: Transaction) =>
  tr.getMeta(aiSuggestionDecorationsKey) as AISuggestionMeta | undefined;

type AISuggestionDecorationState = {
  suggestions: AISuggestion[];
  focusedId: string | null;
  decorationSet: DecorationSet;
};

/**
 * Severity → CSS modifier class. Shared with the paged editor's
 * suggestion overlay so both renderers stay on the same class names.
 */
export const AI_SUGGESTION_SEVERITY_CLASS: Record<
  AISuggestionSeverity,
  string
> = {
  typo: "folio-ai-suggestion--typo",
  style: "folio-ai-suggestion--style",
  substantive: "folio-ai-suggestion--substantive",
};

/**
 * Lazy DOM factory for the focused suggestion's in-text replacement
 * preview. Returned as a closure so the element is only created when
 * the view draws the widget (keeps the build side-effect free for
 * headless state updates).
 */
function buildReplacementWidget(suggestion: AISuggestion): () => HTMLElement {
  return () => {
    const span = document.createElement("span");
    span.className = "folio-ai-suggestion--focused-replacement";
    span.dataset["folioAiSuggestionId"] = suggestion.id;
    span.contentEditable = "false";
    span.textContent = suggestion.suggestedText;
    return span;
  };
}

function buildDecorationSet(
  doc: PMNode,
  suggestions: AISuggestion[],
  focusedId: string | null,
): DecorationSet {
  if (suggestions.length === 0) {
    return DecorationSet.empty;
  }

  const docSize = doc.content.size;
  const decorations: Decoration[] = [];

  for (const suggestion of suggestions) {
    if (suggestion.status !== "pending") {
      continue;
    }
    const from = Math.max(0, Math.min(suggestion.range.from, docSize));
    const to = Math.max(from, Math.min(suggestion.range.to, docSize));
    if (to === from) {
      continue;
    }
    const isFocused = focusedId === suggestion.id;
    decorations.push(
      Decoration.inline(
        from,
        to,
        {
          class: [
            "folio-ai-suggestion",
            AI_SUGGESTION_SEVERITY_CLASS[suggestion.severity],
            isFocused ? "folio-ai-suggestion--focused" : "",
            isFocused ? "folio-ai-suggestion--focused-original" : "",
          ]
            .filter(Boolean)
            .join(" "),
          "data-folio-ai-suggestion-id": suggestion.id,
        },
        { inclusiveStart: false, inclusiveEnd: false },
      ),
    );
    // The focused suggestion previews its change in the document
    // itself: the original range reads as deleted (see the
    // `--focused-original` class above) and the proposed text is
    // injected right after it as a widget. A pure deletion (empty
    // suggestedText) has nothing to inject — the strikethrough alone
    // carries the preview.
    if (isFocused && suggestion.suggestedText.length > 0) {
      decorations.push(
        Decoration.widget(to, buildReplacementWidget(suggestion), {
          side: 1,
          marks: [],
          ignoreSelection: true,
          key: `folio-ai-suggestion-replacement-${suggestion.id}`,
        }),
      );
    }
  }

  return DecorationSet.create(doc, decorations);
}

/**
 * ProseMirror plugin that renders AI suggestions as inline decorations.
 *
 * Use {@link setAISuggestionsMeta} to update the list, and
 * {@link setFocusedSuggestionMeta} to highlight the active one when the
 * user navigates the review panel.
 */
export function createAISuggestionDecorationsPlugin(): Plugin<AISuggestionDecorationState> {
  return new Plugin<AISuggestionDecorationState>({
    key: aiSuggestionDecorationsKey.createKey(),
    viewState: {
      key: aiSuggestionDecorationsKey.key,
      repeat: repeatAISuggestions,
    } satisfies ViewStatePlugin,
    state: {
      init(_, state): AISuggestionDecorationState {
        return {
          suggestions: [],
          focusedId: null,
          decorationSet: buildDecorationSet(state.doc, [], null),
        };
      },
      apply(tr, prev, _oldState, newState): AISuggestionDecorationState {
        const setMeta = messageOf(tr);

        if (setMeta?.type === SET_META) {
          return {
            suggestions: setMeta.suggestions,
            focusedId: prev.focusedId,
            decorationSet: buildDecorationSet(
              newState.doc,
              setMeta.suggestions,
              prev.focusedId,
            ),
          };
        }

        if (setMeta?.type === FOCUS_META) {
          return {
            suggestions: prev.suggestions,
            focusedId: setMeta.focusedId,
            decorationSet: buildDecorationSet(
              newState.doc,
              prev.suggestions,
              setMeta.focusedId,
            ),
          };
        }

        if (tr.docChanged) {
          if (prev.suggestions.length === 0) {
            return prev;
          }
          const positions = committedPositions(tr);
          // oxlint-disable-next-line unicorn/no-array-method-this-argument -- DecorationSet.map is not Array#map
          const mapped = prev.decorationSet.map(positions, tr.doc);
          // Remap the suggestion ranges alongside the decoration set
          // (same bias as the non-inclusive inline decorations) so
          // consumers that project the ranges themselves — the paged
          // editor's suggestion overlay — keep pointing at the moved
          // text after edits.
          const suggestions = prev.suggestions.map((suggestion) => ({
            ...suggestion,
            range: {
              // oxlint-disable-next-line unicorn/no-array-method-this-argument -- Mapping#map is not Array#map
              from: positions.map(suggestion.range.from, 1),
              // oxlint-disable-next-line unicorn/no-array-method-this-argument -- Mapping#map is not Array#map
              to: positions.map(suggestion.range.to, -1),
            },
          }));
          return {
            suggestions,
            focusedId: prev.focusedId,
            decorationSet: mapped,
          };
        }
        return prev;
      },
    },
    props: {
      decorations(state) {
        return (
          aiSuggestionDecorationsKey.getState(state)?.decorationSet ?? null
        );
      },
    },
  });
}

const repeatAISuggestions: RepeatMessage = ({ told, tr, place }) => {
  const meta = messageOf(told);
  tr.setMeta(
    aiSuggestionDecorationsKey,
    meta?.type === SET_META
      ? {
          type: SET_META,
          suggestions: meta.suggestions.map((suggestion) => ({
            ...suggestion,
            range: place(suggestion.range),
          })),
        }
      : meta,
  );
};

export function setAISuggestionsMeta(suggestions: AISuggestion[]): {
  key: PluginKeyOwner<AISuggestionDecorationState>;
  payload: { type: typeof SET_META; suggestions: AISuggestion[] };
} {
  return {
    key: aiSuggestionDecorationsKey,
    payload: { type: SET_META, suggestions },
  };
}

export function setFocusedSuggestionMeta(focusedId: string | null): {
  key: PluginKeyOwner<AISuggestionDecorationState>;
  payload: { type: typeof FOCUS_META; focusedId: string | null };
} {
  return {
    key: aiSuggestionDecorationsKey,
    payload: { type: FOCUS_META, focusedId },
  };
}
