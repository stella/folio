---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Keep bookmarks and move boundaries at the same hyperlink edges when rejecting revisions together or separately.

All editors of a shared room and the room itself have to run the same version. Save a room that has stored history to a new base document before the update: an undo recorded before it may not replay, and such a room is then refused with `restoreFailed`, its records left as they are.
