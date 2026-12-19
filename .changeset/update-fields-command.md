---
"@stll/docx-core": minor
"@stll/folio-core": minor
"@stll/folio-react": minor
"@stll/folio-vue": minor
---

Add an Update Fields command (`await editor.updateFields()`, bound to `F9`) that loads on demand and recomputes unlocked main-story `REF`, `PAGEREF` (including language-localized `\p` relative position labels), `SEQ`, `STYLEREF`, table and nested `=` formulas, `IF`, `COMPARE`, `DOCPROPERTY`, `DOCVARIABLE`, document counts, and date/time fields as a single undoable edit that respects suggesting mode, `w:documentProtection`, and peer convergence.
