---
"@stll/folio-core": patch
---

The PDF display list clips table cell content that overflows its cell, as the editor's page painter does: text past a fixed-height row (`w:hRule="exact"`) is cut off at the cell's edge. A cell that floats a text box or picture of its own clips only its flow content, inside its padding. Floating text boxes and pictures in table cells paint above every cell of their table in both painters, so a box reaching into the next row covers it; the PDF now paints floating pictures in table cells.
