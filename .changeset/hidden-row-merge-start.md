---
"@stll/folio-core": patch
---

Show a vertically merged table cell whose merge starts in a hidden row (`w:trPr/w:hidden` on the row holding the `w:vMerge` restart) from the first shown row it covers, with its content and top edge, instead of painting nothing there and doubling the edge between the rows around it.
