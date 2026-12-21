---
"@stll/docx-core": patch
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

The link popup's Edit and Remove run the editor's own hyperlink commands over the link under the caret, so an editor whose edits go through its session takes them, tracked when it suggests. `editHyperlinkAtCursor` and `removeHyperlinkAtCursor` take the editor's command registry as `commands`, and both take the popup's `popupHref` to pick the link at the seam of two. An edit that keeps the link's text changes only its address and keeps the text's formatting. A link run holding a tab or a field is taken whole. Where the edit cannot be made (a read-only editor, a header, footer or note editor) they return `false` and leave the selection as it was, and the Vue popup stays open as the React one does.

Setting a link over an existing link changes only its address: the link's frame, history flag, tooltip (unless a new one is given) and location in the target document stay. The location goes when the link turns to an anchor in the same document.
