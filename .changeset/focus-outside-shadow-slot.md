---
"@stll/folio-core": patch
---

Keep the original editor container as the boundary in `isFocusOutside` when climbing across shadow roots so slotted light-DOM fields count as outside.
