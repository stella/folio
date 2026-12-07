---
"@stll/folio-core": patch
---

Fall back to a serif Hangul face for an unavailable family whose font-table entry names a Korean `w:charset` (Hangul or Johab) with `w:family` roman, instead of a Latin serif stack that leaves the platform to pick a sans Hangul face.
