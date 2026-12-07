---
"@stll/folio-core": patch
---

A `w:lastRenderedPageBreak` inside a paragraph now settles the page movement before it, so a later cached marker in the middle of a page no longer drops its paragraph's spacing before. List items that take their `w:numPr` from the paragraph style now count as one list wherever layout compares neighbouring items: a cached marker inside such a list no longer forces an extra page break, and automatic spacing between the items collapses as it does for items that state their numbering directly.
