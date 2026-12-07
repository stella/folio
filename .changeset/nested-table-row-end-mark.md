---
"@stll/folio-core": patch
---

`w:contextualSpacing` in the first row of a table nested in a cell now compares the row's first paragraph with a row end mark, in the default paragraph style, as every later row does: an unstyled contextual paragraph there drops its space before, in layout and in the nested table's measured height.
