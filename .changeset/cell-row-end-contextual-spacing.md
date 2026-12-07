---
"@stll/folio-core": patch
---

Contextual spacing in a table cell now compares the first paragraph of a row's first cell and the last paragraph of its last cell with the row end mark, which is in the default paragraph style. An unstyled paragraph with `w:contextualSpacing` there drops that side's spacing.
