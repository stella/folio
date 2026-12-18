---
"@stll/folio-core": patch
---

Place table cell content inside the border bands layout reserves, so the PDF, the editor page, selection, click mapping and row breaking agree on where a cell's lines sit, including vertically aligned cells. Both painters clip a cell's content, and content floating in tables nested in it, to the band inside its top and bottom border bands across the cell's width, turned cells included; content a cell floats of its own paints unclipped. `tableCellContentBox` returns that band as `clip`, and `tableCellClip` and `TABLE_CELL_CLIP` are removed.
