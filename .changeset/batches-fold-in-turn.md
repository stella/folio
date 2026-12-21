---
"@stll/docx-core": minor
---

A client change carries the batches it applies, in order, each applied whole: `ClientDocumentChange` has `batches` on both `rebased` and `replaced`, and a replaced change's `moves` is a list of batches. `applyDocumentBatches` applies several batches in turn. Breaking for host code that reads a client change: read `change.batches` and apply them in turn (for example with `applyDocumentBatches`) instead of `change.batch`.
