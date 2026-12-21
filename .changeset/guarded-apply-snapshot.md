---
"@stll/folio-core": minor
"@stll/folio-agents": patch
---

`applyOperations`, `applyDocumentOperations`, `applyDocumentOperationsToStory` and `applyFolioAIEditsToBuffer` take a batch read in one of two ways: with `snapshot`, the snapshot its operations were read from, or without one, with `precondition.blockContentHash` on each `replaceBlock`, `deleteBlock` and `mergeBlockWithNext`. `FolioBlockGuardedDocumentOperationBatchInput` names the batch the second form takes. The reviewer bridge in `@stll/folio-agents` applies a version-checked document read against the snapshot it takes after the check.

Breaking: in `@stll/folio-core`, a call without `snapshot` whose batch holds a `replaceBlock`, `deleteBlock` or `mergeBlockWithNext` without `precondition.blockContentHash` no longer compiles. Pass the snapshot the operations were built from (`reviewer.snapshot()`, or `reviewer.snapshotStory(story)` for a story), or give each of those operations its block's content hash.
