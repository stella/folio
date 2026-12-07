---
"@stll/folio-core": patch
"@stll/docx-core": patch
---

Removing a section break, by the Remove Section Break command or by a direct edit that joins or deletes across it, keeps the headers and footers the following section showed: each `w:headerReference` or `w:footerReference` type it took from the removed section moves to its own `w:sectPr`, and a type it states stays its own (ECMA-376 §17.10.5, §17.10.2).
