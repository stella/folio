---
"@stll/folio-core": patch
---

A tracked deletion of a paragraph now counts the paragraphs a pending join runs into it as going with it, so a deleted last paragraph retires no break across a table the batch puts before them, and a deleted paragraph before them stays, emptied, between two tables, as the direct edit leaves them.
