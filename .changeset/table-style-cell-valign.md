---
"@stll/folio-core": patch
---

A table cell that states no `w:vAlign` now takes its vertical alignment from the table style: the whole-table `w:tcPr`, or the conditional `w:tblStylePr/w:tcPr` of the regions it falls in. A whole-table `center` or `bottom` holds for every cell; a cell's own `w:vAlign` still wins, and a style alignment is not written back as the cell's own.
