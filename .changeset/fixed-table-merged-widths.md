---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A fixed-layout table with vertically merged cells takes its column widths from the cells' `w:tcW`, as other fixed-layout tables do. A cell continuing a merge states no width of its own.
