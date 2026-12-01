---
"@stll/folio-core": patch
---

Avoid re-reading both DOCX archives and computing SHA-256 digests during `openCanonicalDocx` by carrying original bytes of rewritten parts from normalization and computing save digests lazily on save.
