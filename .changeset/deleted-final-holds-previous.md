---
"@stll/folio-core": minor
---

A direct `deleteBlock` of a container's final paragraph, where the paragraph before it takes over its mark, now reports `paragraphIdentity` `{ type: "deletedFinalHoldsPrevious", blockId, retiredBlockId }` instead of `joined`: the deleted paragraph's id now holds the previous paragraph's words, and the previous paragraph's id names no block. A tracked `deleteBlock` that takes the mark of the same author's pending inserted paragraph before it reports the same.

Breaking: `FolioAIEditParagraphIdentity` has the new member `deletedFinalHoldsPrevious`, and a direct final-paragraph deletion no longer reports `joined`. Code that switches over the identity's type needs a case for it; code that follows `joined` retirements follows `deletedFinalHoldsPrevious` the same way.
