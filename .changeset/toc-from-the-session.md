---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

A table of contents names its headings' bookmarks from the document's ids, through the editing session. A table edit or a suggestion made in suggesting mode takes its revision id from whoever installed suggestion mode.

Breaking: `insertTableOfContentsInView` returns a `TableOfContentsOutcome` (exported from `@stll/folio-core/prosemirror`, `@stll/folio-react` and `@stll/folio-vue`) instead of a boolean: `applied`, `unchanged`, or `refused` with a `CanonicalRefusalGround`. Only an editor's body view can take one: any other view, such as a header, a note or a view no folio editor runs, is refused with the `notReady` condition and left as it was. The `generateTOC` command does nothing outside an editor's session.
