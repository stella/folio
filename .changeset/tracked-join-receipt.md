---
"@stll/folio-core": patch
---

A tracked operation that takes the paragraph mark of the same author's pending inserted paragraph, which joins that paragraph into the next one at once, now reports the join as `paragraphIdentity` `{ type: "joined", blockId, retiredBlockId }`, or as `deletedFinalHoldsPrevious` where the operation is the deletion of the paragraph whose id then holds the inserted paragraph's words.
