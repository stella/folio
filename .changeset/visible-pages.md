---
"@stll/folio-react": minor
"@stll/folio-vue": minor
"@stll/folio-core": patch
---

Report the current viewport page and total page count through `onPagesChange` after the first layout of each document and whenever either value changes. React and Vue use the same zoom-aware geometry without allocating a list of page heights on scroll.
