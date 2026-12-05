---
"@stll/docx-core": minor
"@stll/folio-core": minor
---

`isWellFormedIdLeaseGrant` (`@stll/docx-core/ops`) states what a leased block needs to stand in a lease table on its own, and the lease table checks restored grants with it. `validateSequencedBatch` accepts revisions from 1, as a sequencer numbers them. `decodeRoomRecord` accepts only records that hold both, so a record it accepts can be restored.
