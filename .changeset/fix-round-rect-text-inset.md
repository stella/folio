---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Text boxes with rounded corners keep their shape on save, are painted with rounded corners in the editor, and hold their text inside the corners. A box that grows with its text is measured and painted with the same corner radius and insets. PDF export insets the text, still draws the corners square, and reports it.
