---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Defer mounting the hidden ProseMirror EditorView until after the first painted page while reusing the prepared canonical session state, and route imperative editor ref methods through a single view-creation policy.
