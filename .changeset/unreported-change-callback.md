---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

Add `onUnreportedChange`, an optional callback for a change `onChange` has not reported when the editor closes or another document opens in it. It receives the host's own copy of the document, text still being composed included, and the `source` that document was opened from. Vue also emits it as `unreported-change`. `onChange` and `update:document` behave as before.
