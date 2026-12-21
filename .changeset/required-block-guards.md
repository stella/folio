---
"@stll/folio-core": minor
"@stll/folio-agents": minor
"@stll/folio-cli": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

A delete, rewrite or join of a block must name the content hash the block had when the caller read it, unless the batch is pinned to a document version the surface compares with its own just before applying. A surface that cannot compare versions refuses a pinned batch. Every result lists the paragraphs whose content hash the batch changed or created, so a caller keeps its hashes current without reading the document again. `createReviewerBridge` takes `getDocumentVersion` for a host that pins batches to its own document version.

Breaking: in `@stll/folio-core`, `FolioDocumentOperationResult` has a required `paragraphs` field. In `@stll/folio-agents`, `replaceBlock`, `deleteBlock` and `mergeBlockWithNext` require `precondition.blockContentHash` unless the call names a `documentVersion` the bridge verifies; `FolioAgentBridge.applyDocumentOperations` takes `{ read: "document", version, batch }` or `{ read: "blocks", batch }`; and the apply summary carries `read` and `paragraphs`.
