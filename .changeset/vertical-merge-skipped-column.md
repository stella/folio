---
"@stll/folio-core": patch
---

End a vertical merge (`w:vMerge`) at a row that has no cell starting at its column, such as a row whose `w:gridBefore` covers it, a shorter row, or a wider cell, instead of joining a later continuation across that row.
