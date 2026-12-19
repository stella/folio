---
"@stll/folio-core": patch
---

Size the rows a table continuation opens with for the edges its page shows, so a cell that paints its own top edge on the new page keeps its content inside the row; both painters, hit testing, selection and field placement read those heights from the fragment. A row split across pages breaks between lines where its page places them, and a merged cell that opens a continuation grows the row it spans into to hold its content. A table cell edge reserves the band content placement reads, and a zero-width hairline paints over the box edge without reserving one. Selection places a cell's lines where the cell paints them when paragraph spacing collapses inside it. A continuation or split row that starts at a hidden row opens at the first row it shows, and both painters draw a page-placed table's top edges from the rows above its layout placed, so the band a cell paints is the band its content sits below.
