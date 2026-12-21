---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

Inserting a symbol, a picture or a table of contents, setting a content control's value and pasting plain text in Vue now go through the editing session, so they are undone with other edits and saved. A picture pasted on its own from the clipboard is inserted. Filling a content control, removing one and replacing a picture are refused under their own named capability gaps. Footnote and endnote editors refuse edits while the editor is read-only and follow a read-only switch, as header and footer editors do. A picture pasted from the clipboard goes into the document it was pasted in: if another document opens while it is read, the paste is refused.

Breaking: `applySuggestions` and `ApplyResult` are removed. `suggestionOperations` builds the document-operation batch for a set of AI suggestions instead, and the host applies it through the editor's `applyDocumentOperations`:

- before: `const { outcome } = applySuggestions({ view, suggestions, mode, author });`
- now: `const { snapshot, batch, stale } = suggestionOperations({ doc, suggestions, mode }); editorRef.current.applyDocumentOperations({ snapshot, batch, undefinedReferences: "refuse" });`

Each suggestion that cannot apply is returned in `stale` with its reason: `notFound`, `overlapsEarlier`, `notInOneParagraph` or `unchanged`.

Breaking: the editor refs no longer take a host's own transaction. `dispatch` is removed from `PagedEditorRef`, Vue's editor ref API, `FolioEditor` and `HiddenEditorApi`; express the change as document operations through `applyDocumentOperations`.

Breaking: inserting a table of contents returns a `DocumentEditOutcome`; `TableOfContentsOutcome` is removed.

Breaking: `DOCUMENT_EDIT_KIND` names content control edits as `contentControlValue`, `contentControlContent` and `contentControlRemoval` in place of `contentControl`, adds `tableOfContents`, and drops `suggestions` and `hostTransaction`.
