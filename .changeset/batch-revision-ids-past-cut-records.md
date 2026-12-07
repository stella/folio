---
"@stll/folio-core": patch
"@stll/docx-core": minor
---

A batch takes each operation's revision ids past every id an earlier operation wrote, including the id of a pending insertion an edit inside it cut in two. `@stll/docx-core/ops` exports `packageHoldsRevisionId`.
