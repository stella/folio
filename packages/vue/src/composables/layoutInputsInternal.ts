/**
 * Option keys whose changes trigger a re-layout in `useDocxEditor`.
 * Shared between the watcher in `useDocxEditor.ts` and the deferred-view test
 * so every watched input is proven to take effect before mount.
 */
export type VueLayoutInputKey =
  | "showMarginGuides"
  | "marginGuideColor"
  | "pageRenderer"
  | "markupView"
  | "showCommentHighlights"
  | "altChunkMarkerText";

export const VUE_LAYOUT_INPUT_KEYS: readonly VueLayoutInputKey[] = [
  "showMarginGuides",
  "marginGuideColor",
  "pageRenderer",
  "markupView",
  "showCommentHighlights",
  "altChunkMarkerText",
];
