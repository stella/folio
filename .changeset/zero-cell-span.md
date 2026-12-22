---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

`@stll/docx-core/model` exports `gridSpanInColumns`, the number of grid columns a cell's span covers. A span of 0 covers one column, and the editor conversion, serializer, markdown rendering, field updates and table utilities now read it so rather than as no columns.
