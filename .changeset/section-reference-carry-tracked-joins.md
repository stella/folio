---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Accepting a tracked join or deletion across a section break now keeps the headers and footers the following section showed, as the same edit made directly does: each `w:headerReference` or `w:footerReference` type it took from the removed section moves to its own `w:sectPr`. Rejecting it restores every section as it was. The editor's Remove Section Break command follows the same rule for a following section that ends at a paragraph.
