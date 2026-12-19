---
"@stll/folio-core": patch
---

Remove the unused `TableRow.breakBefore` field and the table layout branches that read it: no document conversion sets it, since a page break inside a table cell does not break the page.
