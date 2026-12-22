---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

A table grid change records each snapshot column as `{ kind: "stated", width }` or `{ kind: "unstated" }` in `columns`, replacing `columnWidths` and its `undefined` entries. A grid change sent to a peer now keeps a column that stated no width as `<w:gridCol/>` instead of writing a zero width, and the wire checks a table's grid change whole. The model exports the grid change's geometry check and the revision id check the reader uses.

Breaking: `TableGridChange.columnWidths` is replaced by `columns`.
