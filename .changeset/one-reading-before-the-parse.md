---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Opening a document reads each of its parts once before the parse, where every check used to read them again. `readXml` takes an optional start-tag visitor, and an element scan can limit which source spans it keeps.
