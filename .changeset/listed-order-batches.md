---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": minor
---

A batch of document operations gives exactly what the same operations give as separate calls in the order listed. Ids, ranges and finds still address the document as it was read, whatever the operations listed before did to it. Operations on one block no longer refuse one another as such: each applies wherever a separate call would, and is skipped for the reason a separate call reports. A `removedContent` skip no longer names the earlier operation in `message`.

A move is one `deleteBlock` and one insertion with the same `moveId`, and takes effect where the later of the two is listed.

Breaking: `@stll/docx-core/ops` no longer exports `orderBatchOperations`, `compareBatchOrder`, `contentRank`, `finalBreakCarrier` or their types.
