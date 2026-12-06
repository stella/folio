---
"@stll/docx-core": minor
---

A room's host can refuse a request before the sequencer sees it: a refused batch is rejected as `notAdmitted` (`BATCH_REJECTION_REASONS.NOT_ADMITTED`) and a refused lease call is refused as `notAdmitted` (`ID_LEASE_REFUSAL_REASONS.NOT_ADMITTED`).
