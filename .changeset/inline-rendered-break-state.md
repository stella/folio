---
"@stll/folio-core": patch
---

A `w:lastRenderedPageBreak` inside a paragraph now settles the page movement before it, so a later cached marker in the middle of a page no longer drops its paragraph's spacing before. Layout now reads list membership from the effective numbering (a stated `w:numPr` over the paragraph style's), so list items numbered through their style count as one list: a cached marker inside such a list no longer forces an extra page break, automatic spacing between the items collapses, and a numbered paragraph keeps its automatic space after at the end of a table cell.
