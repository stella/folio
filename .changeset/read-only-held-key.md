---
"@stll/folio-core": patch
---

A held editing key in a read-only document reports one edit attempt, not one per key repeat. `refuseReadOnlyKey` is the one place that decides this for every read-only key path. `isFocusInInputLike` also treats a `<select>` as input-like.
