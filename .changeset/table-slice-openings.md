---
"@stll/folio-core": patch
---

A later slice of a split table band opens each cell that starts at the cut and still has lines to show, and reserves its top edge. A cell the cut crosses keeps the lines it already showed in place and moves its unshown content down by the growth the opening inserts, including a picture anchored to that content; a cell that showed everything, or whose text is turned, keeps its content in place and only grows. Selection, row breaking, the DOM painter and the display list all wrap that content around a cell's floating pictures at its new place. An exact-height row gives up its top band only while it keeps some height of its own. A page field in such a row takes the page that paints its line in that slice's own geometry, or the row's first page when a part clips that line away.
