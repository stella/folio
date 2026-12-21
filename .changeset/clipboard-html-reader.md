---
"@stll/folio-core": patch
---

`parseClipboardHtml` reads pasted HTML from its markup only. An unused branch that read runs from a `data-folio-content` attribute is removed; no folio writer produces that attribute.
