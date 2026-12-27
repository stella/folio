---
"@stll/folio-core": patch
---

Put a block inserted before a paragraph or table right before it, after a paragraph whose deletion is pending there, so that rejecting the deletion leaves the block where it was put. Blocks one batch puts on either side of such a paragraph stand in document order once the deletion is accepted, not in the order the batch lists them.
