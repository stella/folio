---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Read a text edit whose two ends stand at one offset and select nothing as one caret, however many of its ends name a gap among the markers there: an end that names none takes the gap the other end names, and with neither named the caret stands where an insertion defaults to. Typing there now gives the same document whichever way the gap is named.
