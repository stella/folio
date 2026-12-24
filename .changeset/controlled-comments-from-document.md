---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

The comments of a loaded document stay in it until the host has read them. The `comments` value a host holds when a document loads is no longer written into that document: the editor reports the document's own list through `onCommentsChange`, and a value the host sets after that changes the comments as before.
