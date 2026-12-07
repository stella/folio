---
"@stll/folio-core": patch
---

A paragraph that starts a page because the flow continues there (overflow, a moved keep-with-next chain, a widow move, a column break or a `w:br w:type="page"` in earlier content) now drops its `w:spacing/@w:before`. A page break that starts the paragraph (`w:pageBreakBefore`, or a page break before all of its content) drops it from `compatibilityMode` 15 and keeps it in earlier modes; section breaks keep it.
