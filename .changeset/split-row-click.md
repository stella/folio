---
"@stll/folio-core": patch
---

A click in a table cell resolves to a line the page shows. `hitTestTableCell` lays the cell out as the painters do and picks the line under the click, or the nearest shown line, among those inside the cell's clip and the page's slice of a cut row or cell. Before, it used the cell's first paragraph, so a click on a later page of a cut cell landed in text an earlier page showed. `TableCellHit` carries the resolved paragraph as `paragraph: { block, measure, localY }` in place of `cellBlock` and `cellMeasure`.
