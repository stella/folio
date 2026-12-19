---
"@stll/folio-core": patch
---

The page painter sizes a grid-centred table side rule by `tableCellEdgeInset`, so a rule with no stated width paints the hairline the display list strokes, and paints a cell diagonal at `paintedStrokeWidth` in the border's own colour, so a diagonal thinner than a pixel keeps its width.
