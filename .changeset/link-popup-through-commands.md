---
"@stll/docx-core": patch
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

The link popup's Edit and Remove run the editor's own hyperlink commands over the link under the caret, so an editor whose edits go through its session takes them, tracked when it suggests. `editHyperlinkAtCursor` and `removeHyperlinkAtCursor` take the editor's command registry as `commands`, and both take the popup's `popupHref` to pick the link at the seam of two. An edit that keeps the link's text changes only its address and keeps the text's formatting. A link run holding a tab or a field is taken whole. Both return the edit's outcome from the command that made it: applied, unchanged when the link already reads as asked, or refused with the reason the editor gave, leaving the selection as it was. The popup closes unless the edit is refused.

`executeEditorEdit(view, command, edit)` runs a command that edits the document and returns its `DocumentEditOutcome`: the view's command owner decides it, or the view's gate where no owner takes commands. A command owner registered with `registerEditorCommandOwner` now returns an `EditorCommandDecision` (left to run, ran, or refused with its reason) instead of a boolean.

The popup shows the whole link's text, read from the document by `linkTextAtCursor`, also when the link's runs differ in formatting and the click lands on one of them.

Setting a link over an existing link changes only its address: the link's frame, history flag, tooltip (unless a new one is given), location in the target document and its runs' colour stay. The location goes when the link turns to an anchor in the same document. Writing new text over a link keeps the same fields and the properties of the link's first run.
