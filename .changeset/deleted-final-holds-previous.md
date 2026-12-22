---
"@stll/folio-core": minor
---

A direct `deleteBlock` of a container's final paragraph, where the paragraph before it takes over its mark, now reports `paragraphIdentity` `{ type: "deletedFinalHoldsPrevious", blockId, retiredBlockId }` instead of `joined`: the deleted paragraph's id now holds the previous paragraph's words, and the previous paragraph's id names no block. A host that follows `joined` retirements follows this variant the same way.
