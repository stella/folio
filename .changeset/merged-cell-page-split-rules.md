---
"@stll/folio-core": patch
---

Split vertically merged rows keep an authored page break before an inner row, the fixed box of an exact-height row, a `w:cantSplit` row whole where a cut at its edge allows it, and the footnotes of the rows each page starts. A clipped merged cell keeps its vertical alignment in the DOM painter, and selection leaves out a cell of which a page shows no line.
