---
"@stll/folio-core": patch
---

Show exactly the bookmarked text in REF fields, with the requested letter case, on the page and when fields are updated. References to several paragraphs, breaks or pictures keep their saved result, as do switches that cannot be computed. Updating fields now writes full and relative paragraph numbers for nested lists, and only the position word for a lone `\p`. A bookmark that repeats itself, through a REF field in it or through other bookmarks, has no text to repeat, so those fields keep their saved result.
