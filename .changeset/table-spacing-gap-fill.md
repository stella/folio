---
"@stll/folio-core": patch
---

A table with `w:tblCellSpacing` now paints its `w:tblPr/w:shd` in the gaps around its cells, and a row's `w:tblPrEx/w:shd` in that row's gaps. Cells keep their own fill, or none: the table's fill never shows inside a cell.
