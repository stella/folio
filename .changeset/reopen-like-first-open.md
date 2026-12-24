---
"@stll/folio-core": patch
"@stll/folio-react": patch
---

Open a document that replaces another the way a first one opens: its pages show before the hidden editor view is built, and the first key, paste, click or API call builds it at once. `onEditorViewReady` reports `null` for the replaced document's view, then the new view.
