---
"@stll/folio-core": patch
---

Refine ECMA-376 table border and continued-row layout: resolve `w:vMerge` cell borders per member row with bottom border from the last member, drop the preceding bottom-border band when an exact-height row opens a continued table fragment without its own top border or `w:insideH`, clear only the right cell's own `w:left`/`w:insideV` on collapsed interior edges, center simple side rules on column grid lines for `dxa`/`auto` tables in `compatibilityMode` 15, and keep `w:br` from inflating line height or descent on lines sized by text or inline pictures.
