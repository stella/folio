---
"@stll/folio-core": patch
---

A row added with `insertTableRow` now takes each column's look from the row beside it: the cell properties (widths, borders, shading, alignment), the first paragraph's properties and the first run's character formatting. Run formatting a paragraph style already gives is no longer restated on the new runs.
