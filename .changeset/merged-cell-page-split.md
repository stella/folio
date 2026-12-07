---
"@stll/folio-core": minor
---

The rows a vertically merged cell (`w:vMerge`) covers break across pages as one band: between whole lines of every cell in them, the merged cell included, or at a row boundary inside the merge. The merged cell's remaining lines continue on the next page in its own column. Painting, selection and hit testing take what each page shows of every row from one place, and a click in the merged column beside a later row lands in the merged cell. `TableFragment.cellLineBand.cells` is replaced by `cellLineBand.rows`, one list per row of the band.
