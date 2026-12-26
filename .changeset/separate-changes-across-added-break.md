---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Keep every tracked change its own when a decision removes what stood between two of them, an added paragraph break or other content. Accepting or rejecting one of the changes left there decides that change only.

All editors of a shared room and the room itself have to run the same version. Save a room that has stored history to a new base document before the update: an undo recorded before it may not replay, and such a room is then refused with `restoreFailed`, its records left as they are.
