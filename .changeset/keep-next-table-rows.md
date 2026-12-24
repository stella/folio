---
"@stll/folio-core": patch
---

A table row now stays on one page with the row after it when the first paragraph of its first cell is set to keep with next, and a table whose every row is set that way stays with the paragraph or table after it. Rows that together are taller than a page still break as before.

In the layout engine, `KeepNextGroupInput.tableOpeningHeight` is now `tableHeight`, which also learns the table's role in the group. `KeepNextGroupPlan` has `heightFromTail`, and a `PageTopContinuation` states its `height` and `spaceAfter` apart from `place`. `TableRow` has `continuedFirstCell`.
