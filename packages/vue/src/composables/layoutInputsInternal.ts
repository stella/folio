/**
 * Option keys whose changes trigger a re-layout in `useDocxEditor`.
 * Shared between the watcher in `useDocxEditor.ts` and the deferred-view test
 * so every watched input is proven to take effect before mount.
 */
export const VUE_LAYOUT_INPUT_KEYS = [
  "showMarginGuides",
  "marginGuideColor",
  "pageRenderer",
  "markupView",
  "showCommentHighlights",
  "altChunkMarkerText",
] as const;

export type VueLayoutInputKey = (typeof VUE_LAYOUT_INPUT_KEYS)[number];
