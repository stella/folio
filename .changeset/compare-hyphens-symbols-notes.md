---
"@stll/folio-core": patch
"@stll/folio-cli": patch
---

Comparison keeps non-breaking and soft hyphens written as `w:noBreakHyphen` / `w:softHyphen` in text it inserts, instead of their characters, and rewrites a kept hyphen the revision writes the other way round; verification now tells the two apart. A symbol (`w:sym`) in an inserted or rewritten paragraph is restored rather than dropped. A note the revision adds sits in the notes part where the revision has it, so accepting keeps the revised note order. An edit in a paragraph that runs on across a page break is applied around the break instead of being skipped.
