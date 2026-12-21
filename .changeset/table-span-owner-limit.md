---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": patch
---

A table cell keeps the horizontal span its file states instead of narrowing it to 63 columns, so an edited cell no longer writes back a narrower `w:gridSpan`. The reader takes any table up to `MAX_TABLE_GRID_COLUMNS` grid columns; a table whose spans, skipped columns or grid need more fails the read with a message saying so, rather than being narrowed. `tableGridIsOversized` in `@stll/docx-core/model` states that limit for both the reader and the edit contract. `insertTableColumn` takes a `columnCount` up to the same limit, exported as `FOLIO_MAX_TABLE_COLUMN_COUNT`, and the agent operation schemas state it. Layout places every cell of a grid with no stated widths up to that limit.
