---
"@stll/folio-core": patch
---

The page painter turns a cell's rotated content (`w:textDirection` `btLr` or `tbRl`) about the centre between its edge bands, however each band is painted, as the display list does, rather than about the centre of the padding box inside its CSS borders.
