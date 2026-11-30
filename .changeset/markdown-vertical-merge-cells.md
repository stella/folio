---
"@stll/folio-core": patch
---

Markdown export now resolves vertically merged table cells the way the document readers do: a continuation cell that holds text, or has no merge start above it, is written as a cell of its own instead of being folded into the cell above.
