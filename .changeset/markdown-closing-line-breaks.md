---
"@stll/folio-core": patch
---

Markdown export no longer writes a stray backslash for line breaks that end a paragraph: breaks with nothing but blanks after them are left out, so a paragraph of line breaks alone shows no text, as in the document readers.
