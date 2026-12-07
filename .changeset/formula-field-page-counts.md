---
"@stll/folio-core": patch
---

An `=` formula field whose operands are nested `PAGE`, `NUMPAGES` or `SECTIONPAGES` fields now shows its value for each page and the current page count, e.g. a footer `{ = { NUMPAGES } - 1 }`. Whole-number arithmetic (`+`, `-`, `*`, `^`, unary minus, comparisons, parentheses) with `\*` and digit-only `\#` result switches is evaluated; functions, bookmarks, division, decimals and other switches keep the cached result.
