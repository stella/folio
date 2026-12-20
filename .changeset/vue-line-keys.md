---
"@stll/folio-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Vue moves the caret between lines with the shared navigation, as React does, so quick arrow keys keep their column. On a read-only Vue page, Shift with Up, Down, Home and End extends the selection. Keys pressed while an input method composes text stay with the input method.
