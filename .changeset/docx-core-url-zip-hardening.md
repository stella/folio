---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Reject C0 control characters (U+0000-U+001F) and DEL (U+007F) before external URL parsing, normalize backslash ZIP entry separators before path safety validation, and preserve unreadable or DTD-bearing optional `customXml/` and `docProps/` XML parts as opaque stored bytes on open and round-trip save.
