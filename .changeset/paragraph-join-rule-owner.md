---
"@stll/folio-core": patch
---

Opening a document loads a little less JavaScript: the rule that a paragraph join takes the source attributes from the next paragraph now lives in the module that performs joins.
