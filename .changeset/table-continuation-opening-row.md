---
"@stll/folio-core": patch
---

Size the row a table continuation opens with for the edges its page shows, so a cell that paints its own top edge on the new page keeps its content inside the row; both painters, hit testing, selection and field placement read that height from the fragment. A table cell edge reserves the band content placement reads, and a zero-width hairline paints over the box edge without reserving one.
