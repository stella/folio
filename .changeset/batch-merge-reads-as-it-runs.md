---
"@stll/folio-core": patch
---

A batch that merges a paragraph places blocks beside it as its operations do one at a time: a merge of a blank paragraph runs before a block put before that paragraph, and a paragraph an earlier merge writes its separator into reads as keeping words, so a block put beside its pending join lands where the join leaves it.
