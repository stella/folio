---
"@stll/folio-core": patch
---

Blocks a batch puts in one accepted gap land as they do one at a time: a table put before a paragraph that follows a break pending deletion is refused, as one put after that paragraph is; a block put before a paragraph after ones accepting removes follows every block the batch put among them; and a block put beside a paragraph that a direct deletion in the same batch joins away is placed beside the paragraph now holding it instead of being refused.
