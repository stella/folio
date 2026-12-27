---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

Text typed or pasted into the middle of a content control, link or other inline container and then deleted again leaves the container whole, with its id. A pending insertion beside a container that is deleted no longer joins what stands before it to the container after it. Deleting struck text directly no longer leaves a tracked change beside it that can be neither accepted nor rejected.

All editors of a shared room and the room itself have to run the same version. Save a room that has stored history to a new base document before the update: an undo recorded before it may not replay, and such a room is then refused with `restoreFailed`, its records left as they are.
