---
"@stll/folio-core": patch
"@stll/docx-core": patch
"@stll/folio-react": patch
"@stll/folio-vue": patch
---

A section's `w:pgMar/@w:gutter` now joins the margin it binds, so the text area is narrower by the gutter: the left margin, the right one under `w:rtlGutter`, or the top one when the document sets `w:gutterAtTop`. Under `w:mirrorMargins` the gutter stays on the inside edge of facing pages.
