---
"@stll/folio-core": patch
---

A `w:keepNext` paragraph that cannot fit whole at the end of a page now splits there, its last lines opening the next page with the paragraph it keeps with, instead of moving the whole group and leaving a gap. With `compatibilityMode` 15, a group that does not fit now gives the last lines of its nearest member that may split to the next page; earlier modes still move the group whole from its first member. `planKeepNextGroup` replaces `calculateChainHeight` and `getMidChainIndices` in the layout engine exports.
