---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Deleting a table row that starts a vertical merge hands the merged cell on to the next row also where the merge is a pending change. A table edit that would leave a pending merge without the cell it starts from is refused with `pendingTableChange`: resolve that merge first.
