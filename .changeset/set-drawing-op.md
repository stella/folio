---
"@stll/docx-core": minor
"@stll/folio-core": minor
---

A new `setDrawing` document operation (operation schema 20) sets the editable image of one drawing, inline or anchored: its size, wrap, position, transform, names, alt text, title or outline. It addresses the drawing by its unit in its paragraph, checks the image it replaces, and its inverse restores the previous image exactly. The image keeps its media and identity fields (`IMAGE_MEDIA_FIELDS`), a drawing written back from its raw XML alone is refused, and a unit holding no drawing refuses with the new `drawingNotFound` reason. A concurrent edit of another paragraph passes it unchanged, and a caret in its paragraph keeps its offset. Canonical sessions take the change as a `setDrawing` command in one undo step.

Breaking: envelopes of operation schema 19 and older receive `unsupportedSchema`.
