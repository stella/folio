---
"@stll/docx-core": minor
---

A client change carries the batches it applies, in order, each applied whole: `ClientDocumentChange` has `batches` on both `rebased` and `replaced`, and a replaced change's `moves` is a list of batches. Each batch names its `kind` (`CLIENT_BATCH_KINDS`): a recorded inverse, by which the client takes a pending edit back, or an edit. An inverse applies by inspection, since it may restore what an edit may not make; an edit applies as an operation of its own. Under enforced review a revision decision is refused in either kind, since no recorded inverse holds one. `applyClientBatches` applies a change's batches in turn by their kinds, `applyClientBatch` applies one as the client does, and `applyDocumentBatches` applies plain batches in turn. Breaking for host code that reads a client change: read `change.batches` and apply them with `applyClientBatches` instead of `change.batch`.
