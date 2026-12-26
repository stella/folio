/**
 * Plugins whose state the pages, overlays and menus read. The live editor keeps
 * these whole, so what a host pushes into them is shown.
 */

import type { EditorState, Plugin, Transaction } from "prosemirror-state";

import {
  aiCitationDecorationsKey,
  repeatAICitations,
} from "../prosemirror/plugins/aiCitationDecorations";
import {
  aiSuggestionDecorationsKey,
  repeatAISuggestions,
} from "../prosemirror/plugins/aiSuggestionDecorations";
import { templateDirectivesKey } from "../prosemirror/plugins/templateDirectives";
import { templatePreviewValuesKey } from "../prosemirror/plugins/templatePreviewValues";
import {
  repeatTemplateSlashMenu,
  templateSlashMenuKey,
} from "../prosemirror/plugins/templateSlashMenu";
import { HOLD_SELECTION_META } from "./atomicRanges";
import type { PlaceRange, RepeatMessage } from "./placeRange";

/** A plugin key owner, whatever state its plugins hold. */
type PluginFamily = {
  key: string;
  owns: (plugin: Plugin) => boolean;
  get: (state: EditorState) => Plugin | undefined;
  /** Repeats a message that names positions; any other is repeated as it is. */
  repeat?: RepeatMessage;
};

export const VIEW_STATE_PLUGIN_FAMILIES: readonly PluginFamily[] = [
  { ...aiCitationDecorationsKey, repeat: repeatAICitations },
  { ...aiSuggestionDecorationsKey, repeat: repeatAISuggestions },
  templateDirectivesKey,
  templatePreviewValuesKey,
  { ...templateSlashMenuKey, repeat: repeatTemplateSlashMenu },
];

export const isViewStatePlugin = (plugin: Plugin): boolean =>
  VIEW_STATE_PLUGIN_FAMILIES.some((family) => family.owns(plugin));

/**
 * The plugins with one of each family: the first. A state holds one plugin per
 * family, the editors add their own after the host's, and one a host passes is
 * its choice, with its own callbacks, over the default.
 */
export const withOnePluginPerFamily = (plugins: readonly Plugin[]): Plugin[] =>
  plugins.filter((plugin, index) => {
    const family = VIEW_STATE_PLUGIN_FAMILIES.find((each) => each.owns(plugin));
    return family === undefined || plugins.findIndex(family.owns) === index;
  });

/** What a host told these plugins in one message, for the plugins it told. */
type HostMessage = {
  family: PluginFamily;
  plugin: Plugin;
  told: Transaction;
};

export const hostMessagesOf = (
  state: EditorState,
  transaction: Transaction,
): readonly HostMessage[] =>
  VIEW_STATE_PLUGIN_FAMILIES.flatMap((family) => {
    const plugin = family.get(state);
    return transaction.getMeta(family.key) === undefined || plugin === undefined
      ? []
      : [{ family, plugin, told: transaction }];
  });

type RepeatHostMessagesOptions = {
  state: EditorState;
  messages: readonly HostMessage[];
  place: PlaceRange;
};

/**
 * A state told the same again, its selection held; a plugin that was replaced
 * since hears nothing.
 */
export const repeatHostMessages = ({
  state,
  messages,
  place,
}: RepeatHostMessagesOptions): EditorState => {
  const heard = messages.filter(
    ({ family, plugin }) => family.get(state) === plugin,
  );
  if (heard.length === 0) return state;
  const tr = state.tr.setMeta(HOLD_SELECTION_META, true);
  for (const { family, told } of heard)
    if (family.repeat) family.repeat({ told, tr, place });
    else tr.setMeta(family.key, told.getMeta(family.key));
  return state.apply(tr);
};
