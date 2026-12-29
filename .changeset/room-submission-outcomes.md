---
"@stll/folio-core": minor
"@stll/docx-core": patch
---

Hosts that switch on room errors can keep serving after `submissionFailed` and should restore the Yjs authority from its journal after `authorityStopped`. A client receives the existing `invalidOperation` refusal if a submission cannot be prepared.
