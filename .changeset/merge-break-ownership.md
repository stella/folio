---
"@stll/docx-core": minor
"@stll/folio-core": patch
---

Use the same ownership rule for inserted and moved paragraph breaks when ordering and applying tracked merges. The new `isOwnAddedParagraphMark` helper in `@stll/docx-core/ops` exposes this rule.
