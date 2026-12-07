---
"@stll/folio-core": patch
---

From compatibility mode 14 (`w:compatSetting` `compatibilityMode`), a run of spaces that touches a no-break space (U+00A0) offers no line break on either side of it, so the words around the group wrap as one word, across runs and field results. Spaces that end a paragraph or stand before a line break still hang, and a group wider than its line is cut by character. Earlier modes keep breaking after the space.
