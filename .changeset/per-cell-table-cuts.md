---
"@stll/folio-core": patch
---

Break each cell of a table row at its own last line or row boundary when no boundary every cell shares fits on a page. A cell's next page resumes where its last one ended, so space, shading and borders between its lines stay visible, and a nested table opens there with its own top edge. `TableFragment.cellLineBand` becomes `cellBands`, which lists what the fragment shows of each cell.
