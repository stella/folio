---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Check a drawing's image whole on the wire, every nested record to its leaves, and refuse a drawing command at a position outside the document as stale. A drawing command keeps the markup the reader captured: it may drop or restore it in its own part, never author it.
