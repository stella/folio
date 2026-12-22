---
"@stll/folio-core": patch
---

A saved cell writes each `w:tcPr` child once. A single-cell row whose cell states a `w:gridSpan` of 0 or 1 no longer gains a second, inferred one, and an edit to a cell property the reader kept in its source form replaces that form instead of writing beside it. A foreign element that shares a cell property's local name is kept. Tracked changes retain previous table, row and cell properties when the file binds a different prefix to the main namespace. Column actions insert beside the entire selected cell and keep widths aligned. Merging cells and splitting vertical merges preserve their content.
