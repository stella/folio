---
"@stll/folio-core": minor
---

A committed batch names its kind: each batch of a `CanonicalCommittedBatch` has `kind`, an edit for a local commit and the client change's own kind for a remote one, whose recorded inverses apply by inspection. A save mirror replays a commit with `applyClientBatches` from `@stll/docx-core/ops`.
