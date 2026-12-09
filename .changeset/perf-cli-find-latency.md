---
"@stll/folio-agents": patch
"@stll/folio-cli": patch
---

Lazy-load heavy CLI command modules, avoid eager barrel imports on read paths, and skip the redundant paragraph-id normalization pass on read-only opens.
