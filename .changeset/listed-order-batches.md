---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": minor
---

A batch of document operations gives exactly what the same operations give as separate calls in the order listed. Ids, ranges and finds still address the document as it was read, whatever the operations listed before did to it. Operations on one block no longer refuse one another as such: each applies wherever a separate call would, and is skipped for the reason a separate call reports. A `removedContent` skip no longer names the earlier operation in `message`.

A tracked batch is refused like single edits when accepting all would lose a comment it added. A range still holds when an operation listed before it puts a comment inside it, and a block placed beside a table stays there when the paragraph naming the table is deleted.

The rules are in `docs/document-operation-batches.md`.

A move is one `deleteBlock` and one insertion with the same `moveId`, and takes effect where the later of the two is listed.

Breaking: `@stll/docx-core/ops` no longer exports the helpers that ordered a batch: `BATCH_ANNOTATION_KINDS`, `compareBatchOrder`, `contentRank`, `deletionRemovesBlock`, `finalBreakCarrier`, `groupInsertionRuns`, `orderAddressingBeforeRemoval` and `orderBatchOperations`, and their types `BatchAnnotationKind`, `BatchBlockAccess`, `BatchOrderAddress`, `FinalBreakCandidate` and `FinalBreakCarrier`.

It exports what following an address through applied operations needs instead: `operationTargets` (the paragraphs an operation names), `mapPositionOverOp` (where a text position stands after one operation) with its `SequencedOpEffect`, `inlineInsertionWidth` (the units an insertion at one point adds) and `receiverTakesBlock` (whether a block can take over a deleted paragraph's break).

A pending paragraph deletion whose break a new block took over records where the break came from, in the new optional `ParagraphMarkDeletion.takenFrom` (type `TakenBreakSource`).
