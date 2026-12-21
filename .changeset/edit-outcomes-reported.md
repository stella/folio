---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

Every edit made outside the session's operations now reports what became of it. Picture, link, symbol, plain-text paste, content control and suggestion edits, and a transaction dispatched through the editor's ref, return a `DocumentEditOutcome`: `applied`, `unchanged`, or `refused` with the edit and the editor's reason. A refused edit leaves the page showing the document, and the editor tells the user each time, naming the edit. Dialogs and popups close, and a picture stays selected, only when the edit applied.
