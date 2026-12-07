---
"@stll/folio-core": patch
---

A table row's `w:tblPrEx` now lays out: its `w:tblCellMar` sets that row's cell margins side by side over the table's (a cell's `w:tcMar` still wins), its `w:tblBorders` replaces the table edges it states for that row's cells, and its `w:jc` places the row unless the row's own `w:trPr/w:jc` does. The resolved values stay the row's on save.
