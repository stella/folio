---
"@stll/folio-core": patch
"@stll/folio-cli": patch
---

Hold the tab-room leadership lock until in-flight journal appends settle and recheck lease staleness under the swap lock before removing a lock file.
