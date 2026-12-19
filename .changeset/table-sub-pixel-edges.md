---
"@stll/folio-core": patch
---

The page painter paints a table cell edge thinner than a pixel as a band of its authored width (`paintedStrokeWidth`), as the display list strokes it, and places the cell's content inside that band (`tableCellEdgeInset`) rather than inside the device pixel CSS widens the border to.
