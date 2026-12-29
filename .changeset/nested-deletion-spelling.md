---
"@stll/folio-core": patch
---

Keep the spelling of deleted text through content controls, tags and fields.

Use the same folio version across a shared document. Version 0.110.0 can show
an empty change when a deletion contains an insertion or move with deleted
text. It keeps the text on save, but rejecting the deletion there can leave
the text hidden. This depends on the markup, regardless of which application
wrote the file.
