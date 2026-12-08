---
"@stll/folio-core": patch
---

A paragraph insertion that stays in a table cell is refused with `pendingDeletion` when the cell's row or the cell itself is pending deletion, since accepting that deletion would take the paragraph away; `tablePlacement: "besideTable"` still places it beside the table.
