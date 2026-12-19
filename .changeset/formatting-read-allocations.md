---
"@stll/folio-core": patch
---

Reduce temporary allocations when opening DOCX files by reading formatting children directly and allocating preservation records only for captured markup.
