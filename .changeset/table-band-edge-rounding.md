---
"@stll/folio-core": patch
---

Table band decisions (`isOutsideBand`, and the new `startsInBand` that `tableRowAbove` reads) allow a rounding error at a band edge, so a nested table that a page break cuts opens with its own top edge in the display list as it does on the editor page.
