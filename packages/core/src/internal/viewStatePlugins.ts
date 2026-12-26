/**
 * Plugins whose state the pages, overlays and menus read. The live editor keeps
 * these whole, so what a host pushes into them is shown.
 */

import type { EditorState, Plugin, Transaction } from "prosemirror-state";

import { aiCitationDecorationsKey } from "../prosemirror/plugins/aiCitationDecorations";
import { aiSuggestionDecorationsKey } from "../prosemirror/plugins/aiSuggestionDecorations";
import { templateDirectivesKey } from "../prosemirror/plugins/templateDirectives";
import { templatePreviewValuesKey } from "../prosemirror/plugins/templatePreviewValues";
import { templateSlashMenuKey } from "../prosemirror/plugins/templateSlashMenu";

/** A plugin key owner, whatever state its plugins hold. */
type PluginFamily = {
  key: string;
  owns: (plugin: Plugin) => boolean;
  get: (state: EditorState) => Plugin | undefined;
};

export const VIEW_STATE_PLUGIN_FAMILIES: readonly PluginFamily[] = [
  aiCitationDecorationsKey,
  aiSuggestionDecorationsKey,
  templateDirectivesKey,
  templatePreviewValuesKey,
  templateSlashMenuKey,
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

/** A state with what a transaction tells these plugins, and nothing else of it. */
export const withViewStateOf = (
  state: EditorState,
  transaction: Transaction,
): EditorState => {
  const told = VIEW_STATE_PLUGIN_FAMILIES.filter(
    ({ key }) => transaction.getMeta(key) !== undefined,
  );
  if (told.length === 0) return state;
  const { tr } = state;
  for (const { key } of told) tr.setMeta(key, transaction.getMeta(key));
  return state.apply(tr);
};
