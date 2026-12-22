---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-agents": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

Preserve table spans up to 4,096 columns through edits and saves. Each table can use up to one million extra slots beyond the first 63 columns per row, including tracked alternatives. Column insertion and cell splitting keep the 63-column authoring limit.
