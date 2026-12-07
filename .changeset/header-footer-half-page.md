---
"@stll/folio-core": patch
---

A header or footer now holds at most half the page height, measured from its first line. The first line that would end past that point, and every in-flow block after it, takes no height and is not painted, so the body starts below the last line that fits instead of being pushed off the page. Objects anchored in the header or footer keep their place.
