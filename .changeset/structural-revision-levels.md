---
"@stll/docx-core": minor
"@stll/folio-core": minor
---

A table row's structural revision is typed `TableRowStructuralChange` (row insertion or deletion) and a cell's `TableCellStructuralChange` (cell insertion, deletion or merge), including the one a cell property revision records. `TableStructuralChangeInfo` is their union. The operation wire refuses a row or cell carrying the other level's kind.

Breaking: a row's `structuralChange` accepts only row kinds, and a cell's `structuralChange` and a cell property revision's `previousStructuralChange` accept only cell kinds.
