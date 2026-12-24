---
"@stll/folio-core": patch
---

Table rows whose paragraphs are set to keep with next now stay on one page with the row after them, and a table whose every row is set that way stays with the paragraph or table after it. Rows that together are taller than a page still break as before.

In the layout engine, `KeepNextGroupInput.tableOpeningHeight` is now `tableHeight`, which also learns the table's role in the group. `KeepNextGroupPlan` has `heightFromTail`, and a `PageTopContinuation` states its `height` and `spaceAfter` apart from `place`.
