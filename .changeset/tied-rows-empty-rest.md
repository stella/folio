---
"@stll/folio-core": patch
---

Start a page with the next row of a table when rows tied by a merged cell break inside a row whose text already ended: that row fills the space left on its page, and the empty rest of its minimum height no longer opens the next one. A row whose minimum height is larger than a page keeps its height across pages.
