/**
 * Plugins whose state the pages, overlays and menus read. The live editor keeps
 * these whole, so what a host pushes into them is shown.
 */

import type { EditorState, Plugin, Transaction } from "prosemirror-state";

import { HOLD_SELECTION_META } from "./atomicRanges";
import type { PlaceRange, RepeatMessage } from "./placeRange";

/**
 * What a view-state plugin says of itself in its spec, as `viewState`. The
 * plugins name themselves so that an editor loads only those its host passes.
 */
export type ViewStatePlugin = {
  /** The key of its family's messages. */
  key: string;
  /** Repeats a message that names positions; any other is repeated as it is. */
  repeat?: RepeatMessage;
};

const viewStateOf = ({ spec }: Plugin) =>
  spec["viewState"] as ViewStatePlugin | undefined;

export const isViewStatePlugin = (plugin: Plugin): boolean =>
  viewStateOf(plugin) !== undefined;

/**
 * The plugins with one of each family: the first. A state holds one plugin per
 * family, the editors add their own after the host's, and one a host passes is
 * its choice, with its own callbacks, over the default.
 */
export const withOnePluginPerFamily = (
  plugins: readonly Plugin[],
): Plugin[] => {
  const seen = new Set<string>();
  return plugins.filter((plugin) => {
    const key = viewStateOf(plugin)?.key;
    if (key === undefined) return true;
    const isFirst = !seen.has(key);
    seen.add(key);
    return isFirst;
  });
};

/** What a host told these plugins in one message, for the plugins it told. */
type HostMessage = {
  family: ViewStatePlugin;
  plugin: Plugin;
  told: Transaction;
};

export const hostMessagesOf = (
  { plugins }: EditorState,
  told: Transaction,
): readonly HostMessage[] =>
  plugins.flatMap((plugin) => {
    const family = viewStateOf(plugin);
    return family === undefined || told.getMeta(family.key) === undefined
      ? []
      : [{ family, plugin, told }];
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
  const heard = messages.filter(({ plugin }) => state.plugins.includes(plugin));
  if (heard.length === 0) return state;
  const tr = state.tr.setMeta(HOLD_SELECTION_META, true);
  for (const { family, told } of heard)
    if (family.repeat) family.repeat({ told, tr, place });
    else tr.setMeta(family.key, told.getMeta(family.key));
  return state.apply(tr);
};
