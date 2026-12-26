---
"@stll/folio-core": minor
"@stll/folio-react": patch
"@stll/folio-vue": minor
"@stll/folio-nuxt": minor
---

Run every text drag, cell drag and table resize on the pages through one shared pointer gesture. In the Vue editor, dragging past the end of a cell's text now selects the whole cell, and the insert button stays away while a border is dragged. `useTableResize` is gone: the Vue editor resizes tables itself.
