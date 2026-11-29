---
"@stll/folio-cli": minor
---

`folio fill` tables span the text width of their section, with column widths sized to their content (each column fits its longest word; the rest follows the cell text) or to Markdown delimiter dashes that differ, or to a block's `widths`, and every cell states its width. Cell text takes the new `tableText` style mapping, or else the table style's own alignment, indents and spacing instead of the body text's.
