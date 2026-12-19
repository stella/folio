---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A point comment whose range gains words and later loses them all retires as a range comment does, so its fate is the same whether or not the document was reopened in between. Range coverage reads a range marker inside a pending change where resolving that change leaves it. Accepting deletions that hold a range's two markers keeps the markers when content standing after the acceptance lies between them, as accepting the deletions one at a time does.
