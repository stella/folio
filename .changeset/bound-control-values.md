---
"@stll/folio-core": patch
---

Write an edited plain text control that is bound to a custom XML part back to that part, and to every other control bound to the same value, so the edit stands when the document is opened again. A control no edit changed writes nothing. Opening fills bound controls in headers and footers as in the body, and leaves the formatting of a control that already shows its value.
