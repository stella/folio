---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": minor
---

Vue moves the caret between lines with the shared navigation, as React does, so quick arrow keys keep their column. On a read-only Vue page, Shift with Up, Down, Home and End extends the selection. Keys pressed while an input method composes text stay with the input method. In React and Vue, Up, Down, Home and End pressed right after a typed letter start from the letter's new place on the page. After another document loads, the first Up or Down starts from its own caret, not from a column kept in the document before.

Breaking: `useVisualLineNavigation` from `@stll/folio-vue/composables` takes a required second argument, `finishLayout`, which runs a pending layout so the pages show the view's current state. Pass a function that does nothing if your pages are always painted before a key arrives.
