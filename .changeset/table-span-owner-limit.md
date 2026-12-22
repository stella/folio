---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Preserve table spans up to 4,096 columns through edits and saves. A table wider than 63 columns can hold up to 4,000,000 grid slots, counted as rows times the widest row, including tracked alternatives. Column insertion and cell splitting keep the 63-column authoring limit.
