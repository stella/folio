---
"@stll/folio-core": patch
"@stll/folio-cli": patch
---

`applyTemplatePlan` writes a document when the template is a `.dotx` (a macro-enabled document for a `.dotm`), and the output carries the source's title, author and other built-in properties instead of the template's. The template's company and custom properties stay.
