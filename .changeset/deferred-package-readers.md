---
"@stll/folio-core": patch
---

Load compound document readers only when opening a non-ZIP file, reducing initial downloads for ordinary DOCX files in editors with code splitting.
