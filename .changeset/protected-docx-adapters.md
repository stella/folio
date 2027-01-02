---
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

React and Vue can open password-protected DOCX files read-only with a custom `requestPassword` callback. Changing the `password` prop alone preserves edits to open React documents. React now prompts for a password by default, so hosts that open a password window from `onError` should move that prompt to `requestPassword` to avoid two dialogs.
