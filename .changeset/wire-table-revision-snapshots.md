---
"@stll/docx-core": patch
---

The operation wire checks a table's, row's and cell's property revisions as records, each snapshot as the formatting it would become on a reject, so a malformed snapshot is refused when it arrives rather than when the revision is rejected. Property revision metadata, table structural revisions and a cell's or row's grid counts are checked by type as well.
