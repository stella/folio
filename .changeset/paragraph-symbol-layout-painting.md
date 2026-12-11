---
"@stll/folio-core": patch
---

Refine ECMA-376 paragraph and symbol-run layout painting: stop line-edge highlight, character shading, underline, and strikethrough at trailing ASCII spaces while keeping U+3000 underlined; map Wingdings/Webdings symbol spaces to EM/EN QUAD; and group boxed paragraphs by whole-twip box edges with continuous group shading fill and `w:between` placement below `spaceAfter`.
