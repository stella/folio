---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Format selected cells in one table edit with a separate tracked change for each cell.

Breaking: In document operation schema 21, SET_CELL_PROPS takes a nonempty cells array of { blockId, patch } entries in place of the top-level blockId and patch.
