---
"@stll/folio-core": minor
---

Change where `insertAfterBlock` and `insertBeforeBlock` put a paragraph anchored on a paragraph in a table cell: it now goes in that cell, right after or before the anchor, in every mode, nested tables included, where it used to go beside the outermost table. Batches at contract version 1 get the new placement too; `FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE` lists the new `tablePlacement` key for both operations, so a host can tell the builds apart at runtime. `tablePlacement: "besideTable"` keeps the previous placement, the way to add a paragraph before a table that opens its story. A paragraph or table inserted after an empty content control that ends its container is now refused rather than put at the container's start. Remove the `cellInsertions` option of `applyDocumentOperationsToStory`: comparison now states the placement on each operation it emits.
