---
"@stll/folio-core": patch
"@stll/docx-core": patch
"@stll/folio-cli": patch
---

Text that shares a run with a field's own `begin`, `separate` or `end` character, as an editor writes text typed straight before or after a cross-reference, is now read as text before the field, result text or text after it, so comparison keeps it and verification sees it. A grammar mark beside a restored field no longer stops comparison restoring fields and hyphen elements. A paragraph that takes over or hands on another's mark records the properties that paragraph states, not the indentation its list level projects, so neither accepting nor rejecting adds a direct indentation. A cell's last paragraph that a comparison removes takes the revised properties of the paragraph before it. Verification no longer reports bookmarks and comment ranges the revision places differently as a container or section-structure difference, and its failure details name the values that differ.
