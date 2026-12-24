---
"@stll/folio-core": patch
---

Show exactly the bookmarked text in REF fields, with the requested letter case, on the page and when fields are updated. References to several paragraphs, breaks or pictures keep their saved result, as do switches that cannot be computed. Updating fields now writes full and relative paragraph numbers for nested lists, and only the position word for a lone `\p`. A bookmark whose text reaches itself, through REF fields or formulas in it, nested ones and other bookmarks included, has no text to read, so those fields keep their saved result.
