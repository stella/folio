---
"@stll/folio-core": patch
---

Deliver every sequenced batch, connection change, presence update and session commit to every subscriber when one of them throws, then pass the first error on.
