---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Reduce document opening overhead by avoiding unfocused selection reads on mount and scanning note references and ops contract checks without intermediate allocations.
