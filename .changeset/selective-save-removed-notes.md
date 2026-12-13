---
"@stll/folio-core": patch
---

Patch footnote and endnote parts during canonical structural selective saves even when no note paragraph was directly edited, so removing a note's last reference removes the note part entry instead of keeping it verbatim.
