/**
 * AI Citation Decorations Plugin
 *
 * Renders pointer-back-to-source highlights on Folio (DOCX) ranges
 * cited by an AI answer. Distinct from the suggestion-decoration
 * plugin: citations are read-only pointers (no edit semantics) and
 * usually appear briefly when the user clicks a citation chip in the
 * thread.
 *
 * The host pushes updates via the `setAICitationsMeta` /
 * `setActiveCitationMeta` helpers below.
 */

import type { Node as PMNode } from "prosemirror-model";
import {
  type EditorState,
  Plugin,
  type PluginKey,
  type Transaction,
} from "prosemirror-state";
import { Decoration, DecorationSet } from "prosemirror-view";

import { committedPositions } from "../../internal/committedPositions";
import type { RepeatMessage } from "../../internal/placeRange";
import type { ViewStatePlugin } from "../../internal/viewStatePlugins";
import { createPluginKeyOwner, type PluginKeyOwner } from "../pluginKeyOwner";

export const aiCitationDecorationsKey: Readonly<{
  key: string;
  createKey: () => PluginKey<AICitationDecorationState>;
  owns: (plugin: Plugin<AICitationDecorationState>) => boolean;
  get: (state: EditorState) => Plugin<AICitationDecorationState> | undefined;
  getState: (state: EditorState) => AICitationDecorationState | undefined;
}> = createPluginKeyOwner<AICitationDecorationState>("aiCitationDecorations");

const SET_META = "set";
const ACTIVE_META = "active";

export type AICitationRange = {
  /** Stable id from the thread message. */
  id: string;
  from: number;
  to: number;
};

type AICitationMeta =
  | { type: typeof SET_META; citations: AICitationRange[] }
  | { type: typeof ACTIVE_META; activeId: string | null };

const messageOf = (tr: Transaction) =>
  tr.getMeta(aiCitationDecorationsKey) as AICitationMeta | undefined;

type AICitationDecorationState = {
  citations: AICitationRange[];
  activeId: string | null;
  decorationSet: DecorationSet;
};

function buildDecorationSet(
  doc: PMNode,
  citations: AICitationRange[],
  activeId: string | null,
): DecorationSet {
  if (citations.length === 0) {
    return DecorationSet.empty;
  }
  const docSize = doc.content.size;
  const decorations: Decoration[] = [];
  for (const c of citations) {
    const from = Math.max(0, Math.min(c.from, docSize));
    const to = Math.max(from, Math.min(c.to, docSize));
    if (to === from) {
      continue;
    }
    const isActive = activeId === c.id;
    decorations.push(
      Decoration.inline(
        from,
        to,
        {
          class: [
            "folio-ai-citation",
            isActive ? "folio-ai-citation--active" : "",
          ]
            .filter(Boolean)
            .join(" "),
          "data-folio-ai-citation-id": c.id,
        },
        { inclusiveStart: false, inclusiveEnd: false },
      ),
    );
  }
  return DecorationSet.create(doc, decorations);
}

/**
 * ProseMirror plugin that renders AI citations as inline highlights.
 * Use {@link setAICitationsMeta} / {@link setActiveCitationMeta} to
 * update which ranges are shown and which one is currently active
 * (e.g., the one the user just clicked).
 */
export function createAICitationDecorationsPlugin(): Plugin<AICitationDecorationState> {
  return new Plugin<AICitationDecorationState>({
    key: aiCitationDecorationsKey.createKey(),
    viewState: {
      key: aiCitationDecorationsKey.key,
      repeat: repeatAICitations,
    } satisfies ViewStatePlugin,
    state: {
      init(_, state): AICitationDecorationState {
        return {
          citations: [],
          activeId: null,
          decorationSet: buildDecorationSet(state.doc, [], null),
        };
      },
      apply(tr, prev, _oldState, newState): AICitationDecorationState {
        const meta = messageOf(tr);

        if (meta?.type === SET_META) {
          return {
            citations: meta.citations,
            activeId: prev.activeId,
            decorationSet: buildDecorationSet(
              newState.doc,
              meta.citations,
              prev.activeId,
            ),
          };
        }

        if (meta?.type === ACTIVE_META) {
          return {
            citations: prev.citations,
            activeId: meta.activeId,
            decorationSet: buildDecorationSet(
              newState.doc,
              prev.citations,
              meta.activeId,
            ),
          };
        }

        if (tr.docChanged) {
          if (prev.citations.length === 0) return prev;
          const positions = committedPositions(tr);
          // oxlint-disable-next-line unicorn/no-array-method-this-argument -- DecorationSet.map is not Array#map
          const mapped = prev.decorationSet.map(positions, tr.doc);
          return {
            // A change of the active citation draws them all from these.
            citations: prev.citations.map((citation) => ({
              ...citation,
              // oxlint-disable-next-line unicorn/no-array-method-this-argument -- Mapping#map is not Array#map
              from: positions.map(citation.from, 1),
              // oxlint-disable-next-line unicorn/no-array-method-this-argument -- Mapping#map is not Array#map
              to: positions.map(citation.to, -1),
            })),
            activeId: prev.activeId,
            decorationSet: mapped,
          };
        }
        return prev;
      },
    },
    props: {
      decorations(state) {
        return aiCitationDecorationsKey.getState(state)?.decorationSet ?? null;
      },
    },
  });
}

const repeatAICitations: RepeatMessage = ({ told, tr, place }) => {
  const meta = messageOf(told);
  tr.setMeta(
    aiCitationDecorationsKey,
    meta?.type === SET_META
      ? {
          type: SET_META,
          citations: meta.citations.map((citation) => ({
            ...citation,
            ...place(citation),
          })),
        }
      : meta,
  );
};

export function setAICitationsMeta(citations: AICitationRange[]): {
  key: PluginKeyOwner<AICitationDecorationState>;
  payload: { type: typeof SET_META; citations: AICitationRange[] };
} {
  return {
    key: aiCitationDecorationsKey,
    payload: { type: SET_META, citations },
  };
}

export function setActiveCitationMeta(activeId: string | null): {
  key: PluginKeyOwner<AICitationDecorationState>;
  payload: { type: typeof ACTIVE_META; activeId: string | null };
} {
  return {
    key: aiCitationDecorationsKey,
    payload: { type: ACTIVE_META, activeId },
  };
}
